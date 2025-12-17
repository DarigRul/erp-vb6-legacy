VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CataPrendasDesactivarProd 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Activar/Desactivar Prendas"
   ClientHeight    =   9930
   ClientLeft      =   45
   ClientTop       =   2430
   ClientWidth     =   13260
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9930
   ScaleWidth      =   13260
   StartUpPosition =   2  'CenterScreen
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
      Height          =   255
      Left            =   3600
      OleObjectBlob   =   "CataPrendasDesactivarProd.frx":0000
      TabIndex        =   52
      Top             =   300
      Width           =   1155
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
      Height          =   255
      Left            =   240
      OleObjectBlob   =   "CataPrendasDesactivarProd.frx":007C
      TabIndex        =   51
      Top             =   240
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   780
      OleObjectBlob   =   "CataPrendasDesactivarProd.frx":00EE
      Top             =   9120
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   915
      Index           =   3
      Left            =   10380
      MouseIcon       =   "CataPrendasDesactivarProd.frx":0322
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":062C
      Style           =   1  'Graphical
      TabIndex        =   44
      Top             =   8760
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Volver a Buscar"
      Height          =   915
      Index           =   4
      Left            =   11280
      MouseIcon       =   "CataPrendasDesactivarProd.frx":12F6
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":1600
      Style           =   1  'Graphical
      TabIndex        =   35
      ToolTipText     =   "Cancelar Factura"
      Top             =   8760
      Width           =   915
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Eliminar"
      Height          =   675
      Index           =   2
      Left            =   7890
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":22CA
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   9000
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Copiar"
      Height          =   675
      Index           =   0
      Left            =   5610
      MouseIcon       =   "CataPrendasDesactivarProd.frx":2F94
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":329E
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   9000
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Nuevo"
      Height          =   675
      Index           =   1
      Left            =   6750
      MouseIcon       =   "CataPrendasDesactivarProd.frx":3F68
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":4272
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   9000
      Visible         =   0   'False
      Width           =   855
   End
   Begin TabDlg.SSTab SSTTab0 
      Height          =   7995
      Left            =   120
      TabIndex        =   3
      Top             =   660
      Width           =   12990
      _ExtentX        =   22913
      _ExtentY        =   14102
      _Version        =   393216
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      Enabled         =   0   'False
      TabCaption(0)   =   "Datos Generales"
      TabPicture(0)   =   "CataPrendasDesactivarProd.frx":4F3C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label10"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label11"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label2"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label8"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label5"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label6"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label4"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "LblBaja"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Shape1"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "LblFechaMuestra(0)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "LblEstatusMuestra"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Shape2"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label3(0)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "LblFechaMuestra(1)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label3(1)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "FechaMuestra"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "SkinLabel3"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "FechaBaja"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Prenda(1)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Prenda(0)"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "T1(1)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "T1(2)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "T1(3)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Frame1"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Check1(0)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Check1(1)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Combo1(2)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Combo1(1)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Combo1(3)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "T1(4)"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "Check1(2)"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Option1(0)"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Option1(1)"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "Text1"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "BtnEmail"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "FrmeMaquila"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).ControlCount=   37
      TabCaption(1)   =   "Datos de Confección"
      TabPicture(1)   =   "CataPrendasDesactivarProd.frx":4F58
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "T3(1)"
      Tab(1).Control(1)=   "T3(0)"
      Tab(1).Control(2)=   "Label16"
      Tab(1).Control(3)=   "Label17"
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "Lista de Materiales"
      TabPicture(2)   =   "CataPrendasDesactivarProd.frx":4F74
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "ComboGrid(0)"
      Tab(2).Control(1)=   "TDBGrid1(0)"
      Tab(2).Control(2)=   "Label7"
      Tab(2).ControlCount=   3
      TabCaption(3)   =   "Piezas de Patronaje"
      TabPicture(3)   =   "CataPrendasDesactivarProd.frx":4F90
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label9"
      Tab(3).Control(1)=   "TDBGrid1(1)"
      Tab(3).ControlCount=   2
      Begin VB.Frame FrmeMaquila 
         Caption         =   "Maquila"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   1395
         Left            =   300
         TabIndex        =   58
         Top             =   6420
         Width           =   8475
         Begin PVCurrencyLib.PVCurrency TxtPrecioMuestra 
            Height          =   375
            Left            =   4680
            TabIndex        =   65
            Top             =   840
            Width           =   1335
            _Version        =   524288
            _ExtentX        =   2355
            _ExtentY        =   661
            _StockProps     =   253
            Text            =   "$0.00"
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            Appearance      =   1
            Alignment       =   1
            Value           =   0
         End
         Begin PVCurrencyLib.PVCurrency TxtPrecioProduccion 
            Height          =   375
            Left            =   3120
            TabIndex        =   64
            Top             =   840
            Width           =   1395
            _Version        =   524288
            _ExtentX        =   2461
            _ExtentY        =   661
            _StockProps     =   253
            Text            =   "$0.00"
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            Appearance      =   1
            Alignment       =   1
            Value           =   0
         End
         Begin VB.CommandButton BtnGuardarMaquila 
            Caption         =   "Guardar Información de maquila"
            Height          =   720
            Left            =   6540
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   540
            Width           =   1350
         End
         Begin VB.TextBox TxtCategoria 
            Height          =   375
            Left            =   300
            MaxLength       =   5
            TabIndex        =   60
            Top             =   840
            Width           =   2055
         End
         Begin ACTIVESKINLibCtl.SkinLabel LblCategoria 
            Height          =   315
            Left            =   840
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":4FAC
            TabIndex        =   59
            Top             =   420
            Width           =   1035
         End
         Begin ACTIVESKINLibCtl.SkinLabel LblPrecios 
            Height          =   315
            Index           =   0
            Left            =   4080
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":501C
            TabIndex        =   61
            Top             =   240
            Width           =   1035
         End
         Begin ACTIVESKINLibCtl.SkinLabel LblPrecios 
            Height          =   315
            Index           =   1
            Left            =   3300
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":5088
            TabIndex        =   62
            Top             =   480
            Width           =   1035
         End
         Begin ACTIVESKINLibCtl.SkinLabel LblPrecios 
            Height          =   315
            Index           =   2
            Left            =   4740
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":50FA
            TabIndex        =   63
            Top             =   480
            Width           =   1095
         End
      End
      Begin VB.CommandButton BtnEmail 
         Caption         =   "Guardar y Enviar Correo"
         Height          =   1140
         Left            =   11760
         Picture         =   "CataPrendasDesactivarProd.frx":5168
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   3480
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.TextBox Text1 
         Height          =   1635
         Left            =   8820
         MaxLength       =   500
         MultiLine       =   -1  'True
         TabIndex        =   54
         Top             =   3180
         Visible         =   0   'False
         Width           =   2835
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Devuelto"
         Height          =   255
         Index           =   1
         Left            =   10980
         TabIndex        =   50
         Top             =   1980
         Visible         =   0   'False
         Width           =   1035
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Recibido"
         Height          =   255
         Index           =   0
         Left            =   9480
         TabIndex        =   48
         Top             =   1980
         Visible         =   0   'False
         Width           =   1035
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Activar/Desactivar Prenda Producción"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   2
         Left            =   8700
         TabIndex        =   45
         Top             =   1020
         Width           =   4095
      End
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   4
         Left            =   3540
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   39
         Top             =   1800
         Width           =   1365
      End
      Begin VB.ComboBox ComboGrid 
         Height          =   315
         Index           =   0
         Left            =   -74880
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   5700
         Visible         =   0   'False
         Width           =   1605
      End
      Begin VB.TextBox T3 
         Appearance      =   0  'Flat
         Height          =   1065
         Index           =   1
         Left            =   -74820
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   34
         Top             =   4680
         Width           =   12600
      End
      Begin VB.TextBox T3 
         Appearance      =   0  'Flat
         Height          =   2865
         Index           =   0
         Left            =   -74820
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   33
         Top             =   1080
         Width           =   12600
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   3
         ItemData        =   "CataPrendasDesactivarProd.frx":5E32
         Left            =   3900
         List            =   "CataPrendasDesactivarProd.frx":5E34
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   4800
         Visible         =   0   'False
         Width           =   1995
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   1
         ItemData        =   "CataPrendasDesactivarProd.frx":5E36
         Left            =   6060
         List            =   "CataPrendasDesactivarProd.frx":5E38
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   1800
         Visible         =   0   'False
         Width           =   1995
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   2
         ItemData        =   "CataPrendasDesactivarProd.frx":5E3A
         Left            =   3480
         List            =   "CataPrendasDesactivarProd.frx":5E3C
         TabIndex        =   22
         Top             =   4260
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Activar/Desactivar Prenda Ventas"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   1
         Left            =   8940
         TabIndex        =   20
         Top             =   4980
         Visible         =   0   'False
         Width           =   3735
      End
      Begin VB.CheckBox Check1 
         Caption         =   "¿ Imprimir Etiquetas ?"
         Height          =   195
         Index           =   0
         Left            =   2520
         TabIndex        =   19
         Top             =   5280
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Frame Frame1 
         Caption         =   " Consumo por Prenda "
         Height          =   915
         Left            =   2460
         TabIndex        =   14
         Top             =   3180
         Visible         =   0   'False
         Width           =   3135
         Begin PVCurrencyLib.PVCurrency T2 
            Height          =   285
            Index           =   0
            Left            =   660
            TabIndex        =   15
            Top             =   420
            Width           =   705
            _Version        =   524288
            _ExtentX        =   1244
            _ExtentY        =   503
            _StockProps     =   253
            Text            =   "0.00"
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            Appearance      =   1
            EditMode        =   0
            FormatNegative  =   1
            Symbol          =   ""
            LimitValue      =   -1  'True
            Value           =   0
            ValueMax        =   9999
         End
         Begin PVCurrencyLib.PVCurrency T2 
            Height          =   285
            Index           =   1
            Left            =   2040
            TabIndex        =   17
            Top             =   420
            Width           =   705
            _Version        =   524288
            _ExtentX        =   1244
            _ExtentY        =   503
            _StockProps     =   253
            Text            =   "0.00"
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            Appearance      =   1
            EditMode        =   0
            FormatNegative  =   1
            Symbol          =   ""
            LimitValue      =   -1  'True
            Value           =   0
            ValueMax        =   9999
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":5E3E
            TabIndex        =   16
            Top             =   480
            Width           =   435
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
            Height          =   255
            Left            =   1560
            OleObjectBlob   =   "CataPrendasDesactivarProd.frx":5EA4
            TabIndex        =   18
            Top             =   480
            Width           =   435
         End
      End
      Begin VB.TextBox T1 
         Appearance      =   0  'Flat
         Height          =   3345
         Index           =   3
         Left            =   2100
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         Top             =   2760
         Width           =   5940
      End
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   2
         Left            =   3540
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   10
         Top             =   1380
         Width           =   4425
      End
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   1
         Left            =   5100
         MaxLength       =   50
         TabIndex        =   8
         Top             =   600
         Width           =   4905
      End
      Begin VB.PictureBox Prenda 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2235
         Index           =   0
         Left            =   300
         ScaleHeight     =   3.8
         ScaleMode       =   0  'User
         ScaleWidth      =   2.8
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1695
      End
      Begin VB.PictureBox Prenda 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2235
         Index           =   1
         Left            =   300
         ScaleHeight     =   3.8
         ScaleMode       =   0  'User
         ScaleWidth      =   3.022
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   3900
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker FechaBaja 
         Height          =   345
         Left            =   10080
         TabIndex        =   21
         Top             =   5760
         Visible         =   0   'False
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   609
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   181600257
         CurrentDate     =   42005
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   2520
         OleObjectBlob   =   "CataPrendasDesactivarProd.frx":5F0C
         TabIndex        =   23
         Top             =   4260
         Visible         =   0   'False
         Width           =   1035
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Height          =   5340
         Index           =   0
         Left            =   -74880
         TabIndex        =   36
         Top             =   600
         Width           =   12735
         _ExtentX        =   22463
         _ExtentY        =   9419
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0).NumberFormat=   "Standard"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   14933984
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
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
         DirectionAfterEnter=   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&HFFFFFF&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=37,.valignment=0"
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
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=50,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=17"
         _StyleDefs(40)  =   "Named:id=33:Normal"
         _StyleDefs(41)  =   ":id=33,.parent=0"
         _StyleDefs(42)  =   "Named:id=34:Heading"
         _StyleDefs(43)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(44)  =   ":id=34,.wraptext=-1"
         _StyleDefs(45)  =   "Named:id=35:Footing"
         _StyleDefs(46)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(47)  =   "Named:id=36:Selected"
         _StyleDefs(48)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(49)  =   "Named:id=37:Caption"
         _StyleDefs(50)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(51)  =   "Named:id=38:HighlightRow"
         _StyleDefs(52)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(53)  =   "Named:id=39:EvenRow"
         _StyleDefs(54)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(55)  =   "Named:id=40:OddRow"
         _StyleDefs(56)  =   ":id=40,.parent=33"
         _StyleDefs(57)  =   "Named:id=41:RecordSelector"
         _StyleDefs(58)  =   ":id=41,.parent=34"
         _StyleDefs(59)  =   "Named:id=42:FilterBar"
         _StyleDefs(60)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Height          =   5340
         Index           =   1
         Left            =   -74880
         TabIndex        =   38
         Top             =   600
         Width           =   12735
         _ExtentX        =   22463
         _ExtentY        =   9419
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0).NumberFormat=   "Standard"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   14933984
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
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
         DirectionAfterEnter=   0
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
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=37,.valignment=0"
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
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=50,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=17"
         _StyleDefs(40)  =   "Named:id=33:Normal"
         _StyleDefs(41)  =   ":id=33,.parent=0"
         _StyleDefs(42)  =   "Named:id=34:Heading"
         _StyleDefs(43)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(44)  =   ":id=34,.wraptext=-1"
         _StyleDefs(45)  =   "Named:id=35:Footing"
         _StyleDefs(46)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(47)  =   "Named:id=36:Selected"
         _StyleDefs(48)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(49)  =   "Named:id=37:Caption"
         _StyleDefs(50)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(51)  =   "Named:id=38:HighlightRow"
         _StyleDefs(52)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(53)  =   "Named:id=39:EvenRow"
         _StyleDefs(54)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(55)  =   "Named:id=40:OddRow"
         _StyleDefs(56)  =   ":id=40,.parent=33"
         _StyleDefs(57)  =   "Named:id=41:RecordSelector"
         _StyleDefs(58)  =   ":id=41,.parent=34"
         _StyleDefs(59)  =   "Named:id=42:FilterBar"
         _StyleDefs(60)  =   ":id=42,.parent=33"
      End
      Begin MSComCtl2.DTPicker FechaMuestra 
         Height          =   345
         Left            =   10320
         TabIndex        =   47
         Top             =   2400
         Visible         =   0   'False
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   609
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   181600257
         CurrentDate     =   42005
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         Height          =   195
         Index           =   1
         Left            =   8760
         TabIndex        =   57
         Top             =   1980
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Label LblFechaMuestra 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo de devolución:"
         DragMode        =   1  'Automatic
         ForeColor       =   &H00000080&
         Height          =   195
         Index           =   1
         Left            =   8820
         OLEDropMode     =   1  'Manual
         TabIndex        =   55
         Top             =   2880
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         Height          =   195
         Index           =   0
         Left            =   8760
         TabIndex        =   53
         Top             =   1680
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Shape Shape2 
         BorderStyle     =   3  'Dot
         Height          =   3435
         Left            =   8580
         Top             =   1500
         Visible         =   0   'False
         Width           =   4215
      End
      Begin VB.Label LblEstatusMuestra 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estatus de la Muestra Física"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   9300
         OLEDropMode     =   1  'Manual
         TabIndex        =   49
         Top             =   1620
         Visible         =   0   'False
         Width           =   2940
      End
      Begin VB.Label LblFechaMuestra 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Index           =   0
         Left            =   9600
         OLEDropMode     =   1  'Manual
         TabIndex        =   46
         Top             =   2460
         Visible         =   0   'False
         Width           =   660
      End
      Begin VB.Shape Shape1 
         Height          =   4755
         Left            =   8400
         Top             =   1380
         Width           =   75
      End
      Begin VB.Label LblBaja 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de Desactivación"
         DragMode        =   1  'Automatic
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   9540
         OLEDropMode     =   1  'Manual
         TabIndex        =   43
         Top             =   5400
         Visible         =   0   'False
         Width           =   2595
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Para eliminar una pieza de patronaje, seleccionala y pulsa la tecla SUPR o DEL"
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
         Left            =   -74760
         TabIndex        =   42
         Top             =   360
         Width           =   12465
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Para eliminar un material, seleccionalo y pulsa la tecla SUPR o DEL"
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
         Left            =   -74760
         TabIndex        =   41
         Top             =   360
         Width           =   12465
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo botón"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2100
         TabIndex        =   40
         Top             =   1860
         Width           =   975
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Detalle de Confección"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74700
         TabIndex        =   32
         Top             =   600
         Width           =   12375
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Marcadores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74700
         TabIndex        =   31
         Top             =   4200
         Width           =   12375
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cve. Prenda Prod."
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2520
         TabIndex        =   27
         Top             =   4860
         Visible         =   0   'False
         Width           =   1305
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Largo"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4980
         TabIndex        =   25
         Top             =   1860
         Visible         =   0   'False
         Width           =   1050
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Detalle de la Prenda"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2100
         TabIndex        =   13
         Top             =   2460
         Width           =   1440
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Nota Especial"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2100
         TabIndex        =   11
         Top             =   1440
         Width           =   1470
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Descripción de la Prenda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1800
         TabIndex        =   9
         Top             =   600
         Width           =   3135
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Espalda / Trasero"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   540
         TabIndex        =   7
         Top             =   3600
         Width           =   1290
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Frente"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   1020
         Width           =   1830
      End
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CataPrendasDesactivarProd.frx":5F7E
      Left            =   4800
      List            =   "CataPrendasDesactivarProd.frx":5F80
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   300
      Width           =   2500
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1200
      MaxLength       =   20
      TabIndex        =   0
      Top             =   240
      Width           =   2085
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   915
      Index           =   5
      Left            =   12225
      MouseIcon       =   "CataPrendasDesactivarProd.frx":5F82
      MousePointer    =   99  'Custom
      Picture         =   "CataPrendasDesactivarProd.frx":628C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8760
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   180
      Top             =   9120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   13260
      DesignHeight    =   9930
   End
End
Attribute VB_Name = "CataPrendasDesactivarProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CataPrendas
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una prenda de la lista de prendas.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures :
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim mi_recordset1      As ADODB.Recordset

Dim Query              As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Dim mi_recordsetGrid0  As ADODB.Recordset

Dim mi_recordsetGrid1  As ADODB.Recordset

Dim xConta             As Integer

Dim XEmpresaId         As Integer

Dim VTipoPrendaId      As Integer

Dim vFamTipoPrenda     As String

Dim vsFechaHoy         As String

Dim vEsnuevo           As Boolean

Dim objeto             As Variant

Dim vFilaValidacion    As Integer

Dim aRegsEliminados0() As Integer

Dim aRegsEliminados1() As Integer
Dim vfecha As String
 Dim vAsunto    As String

    Dim vMensaje   As String



Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            Copiar

        Case 1 'Nuevo

            If Len(Trim$(T1(0).Text)) > 0 Then
                Error = False
                Call usersesion.Consulta("Execute BuscarPrenda1 '" & T1(0).Text & "'", mi_conexion, mi_recordset, Error, False)
                
                With mi_recordset

                    If Not .EOF Then
                        MsgBox "La prenda " & T1(0).Text & " YA existe en el cátalogo.", Box_Exclamacion, "Búsqueda de prendas"
                        
                        ValoresIniciales
                        Controles1 False
                        T1(0).SetFocus
'                    Else
'                        Nuevo
                    End If

                End With

            Else
                MsgBox "Es indispensable que digite el número de prenda a desactivar/activar.", Box_Informacion, "Alta de prendas"
                ValoresIniciales
                Controles1 False
                T1(0).SetFocus
            End If

        Case 2
            Eliminar

        Case 3
            guardar

        Case 4 'Cancelar

            If MsgBox("¿ Esta seguro(a) que desea buscar otra prenda ?", Box_Pregunta, "") = vbYes Then
                ValoresIniciales
                Controles1 False
                T1(0).SetFocus
            End If

        Case 5
            Unload Me
    End Select

End Sub

Private Sub BtnEmail_Click()

    Dim DibujoFrente  As String

    Dim DibujoTrasero As String

    Dim CvePrendaProd As Integer
    
            xQuery = "Execute ActualizarPrenda2 "
            xQuery = xQuery & "'" & T1(0).Text & "',"
            xQuery = xQuery & "'" & T1(1).Text & "',"
            xQuery = xQuery & "'" & T1(2).Text & "',"
            xQuery = xQuery & "'" & T1(3).Text & "',"
            xQuery = xQuery & "'" & T1(4).Text & "',"
            xQuery = xQuery & "" & T2(0).Text & ","
            xQuery = xQuery & "" & T2(1).Text & ","
            xQuery = xQuery & "'" & T3(0).Text & "',"
            xQuery = xQuery & "'" & T3(1).Text & "',"
            xQuery = xQuery & "" & Combo1(2).Text & ","
            xQuery = xQuery & "'" & Combo1(1).Text & "',"
            xQuery = xQuery & "'0',"
            xQuery = xQuery & "" & CvePrendaProd & ","
            xQuery = xQuery & "" & VTipoPrendaId & ","
            xQuery = xQuery & "'" & vFamTipoPrenda & "',"
            xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
            xQuery = xQuery & "'" & Label3(0) & "',"
            xQuery = xQuery & "'" & Format(FechaMuestra.value, "dd/mm/yyyy") & "',"
            xQuery = xQuery & "'" & Text1.Text & "',"
            xQuery = xQuery & "" & oUsuario.UsuarioId & ""
    
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
            '*****************************************************************
            'Ficha - Lista de Materiales
            
            registro = registro + GuardarGrid(0)
            
            '*****************************************************************
            'Ficha - Lista de Piezas de patronaje
            
            registro = registro + GuardarGrid(1)
            
            '*****************************************************************
            
            If registro > 0 Then
                MsgBox "El estatus de la prenda se ha guardado", Box_Informacion
            End If



                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then
                    vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                Else
                    vfecha = Format("dd/mm/yyyy hh:mm:ss")
                End If

        
                                        vAsunto = "Devolución de Muestra Fisica Modelo " & T1(0).Text
                                        vMensaje = "Para: Departamento de  Diseño" & _
                                                   Chr(10) & Chr(10) & _
                                                    "Todos o alguno de los materiales de Diseño del modelo " & T1(0).Text & " fueron devueltos debido a que: " & _
                                                    Chr(10) & Chr(10) & _
                                                   Text1.Text & _
                                                   Chr(10) & Chr(10) & _
                                                   "Es necesario realizar estas correciónes para continuar con el proceso de producción" & _
                                                    Chr(10) & Chr(10) & _
                                                   "Atte: Gerencia de Producción" & _
                                                    Chr(10) & Chr(10) & _
                                                   "Fecha y hora de envío: " & vfecha
                                                   
    EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", "diseno@uniformes-altima.com.mx; trazo@uniformes-altima.com.mx; auxmaq1@uniformes-altima.com.mx; jefe.maq@uniformes-altima.com.mx; gloriaislas@uniformes-altima.com.mx; diseno2@uniformes-altima.com.mx; calidad@uniformes-altima.com.mx; coord.prod@uniformes-altima.com.mx; asistente.direccion@uniformes-altima.com.mx", "", vAsunto, vMensaje, ""

     ' EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", "diseno@uniformes-altima.com.mx", "; adangomez@uniformes-altima.com.mx; gloriaislas@uniformes-altima.com.mx; sistemas@uniformes-altima.com.mx", vAsunto, vMensaje, ""
                                   
        MsgBox "Mensaje enviado correctamente", Box_Informacion
      

    ValoresIniciales
    Controles1 False
    T1(0).SetFocus



End Sub




Private Sub BtnGuardarMaquila_Click()
If TxtPrecioMuestra <= TxtPrecioProduccion Then
MsgBox "El precio de Muestra no puede ser menor o igual al precio de Producción", vbCritical, "Altima"
TxtPrecioProduccion.ForeColor = vbRed
TxtPrecioProduccion.SetFocus



Exit Sub
 Else
            xQuery = "Execute ActualizarPrendasMaquila "
            xQuery = xQuery & "'" & T1(0).Text & "',"
            xQuery = xQuery & "'" & TxtCategoria & "',"
            xQuery = xQuery & TxtPrecioProduccion & ","
            xQuery = xQuery & TxtPrecioMuestra
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            MsgBox "Informacion guardada coorrectamente"
            TxtCategoria = ""
            TxtPrecioProduccion = 0
            TxtPrecioMuestra = 0
            ValoresIniciales
            Controles1 False
            T1(0).SetFocus
End If


'
'            xQuery = "Execute ActualizarPrendasMaquila "
'            xQuery = xQuery & "'" & T1(0).Text & "',"
'            xQuery = xQuery & "'" & TxtCategoria & "',"
'            xQuery = xQuery & TxtPrecioProduccion & ","
'            xQuery = xQuery & TxtPrecioMuestra
'
'            Error = False
'            registro = 0
'            Set mi_comando = Nothing
'            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
'            MsgBox "Informacion guardada"
'
'            TxtCategoria = ""
'            TxtPrecioProduccion = 0
'            TxtPrecioMuestra = 0
'
'                ValoresIniciales
'    Controles1 False
'    T1(0).SetFocus
            
End Sub

Private Sub Option1_Click(Index As Integer)
If Option1(0).value = True Then
    Label3(0) = "R"
       LblFechaMuestra(1).Visible = False
    Text1.Visible = False
    BtnEmail.Visible = False
    Text1.Text = Empty
     FechaMuestra.Visible = True
     LblFechaMuestra(0).Visible = True
    
    ElseIf Option1(1).value = True Then
    Label3(0) = "D"
    LblFechaMuestra(1).Visible = True
    Text1.Visible = True
    BtnEmail.Visible = True
     FechaMuestra.Visible = True
     LblFechaMuestra(0).Visible = True
    
    ElseIf Option1(1).value = False Then
     LblFechaMuestra(1).Visible = False
    Text1.Visible = False
    BtnEmail.Visible = False
     
     
End If
End Sub




Private Sub Check1_Click(Index As Integer)

    Select Case Index

        Case 1
'
'            If Check1(Index).value = 1 Then
'                FechaBaja.Visible = True
'                LblBaja.Visible = True
'            Else
'                FechaBaja.Visible = False
''                SSTTab0.Visible = False
'                LblBaja.Visible = False
'            End If
        Case 2
        If Check1(Index).value = 1 Then
            FechaMuestra.Visible = False
            LblFechaMuestra(0).Visible = False
            LblEstatusMuestra.Visible = True
            Option1(0).Visible = True
            Option1(1).Visible = True
            Shape2.Visible = True
            LblFechaMuestra(1).Visible = False
            Text1.Visible = False
            BtnEmail.Visible = False
            
        Else
             FechaMuestra.Visible = False
            LblFechaMuestra(0).Visible = False
            LblEstatusMuestra.Visible = False
            Option1(0).Visible = False
            Option1(1).Visible = False
            Shape2.Visible = False
          
            
        End If
            
            
'            SSTTab0.Visible = False
'            SSTTab0.Visible = True
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Tipo de prenda
        VTipoPrendaId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If
    
    If Index = 0 Then 'Tipo de prenda
        combo1_Validate Index, False
    End If

End Sub

Private Sub Combo1_GotFocus(Index As Integer)

    Select Case Index

        Case 0
            DesplegarAutoCombo Combo1(Index), True
    End Select

End Sub

Private Sub Combo1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyLeft Or KeyCode = vbKeyRight Or KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then 'Desactiva las flechas
        KeyCode = 0
    End If

End Sub

Private Sub Combo1_Keyup(Index As Integer, KeyCode As Integer, Shift As Integer)

    Select Case Index

        Case 0
            AutoCompletarCombo Combo1(Index), Index, KeyCode
    End Select

End Sub

Private Sub AutoCompletarCombo(vCombo As ComboBox, vIndex As Integer, vKeyCode As Integer)

    Static cadena As String

    Dim i         As Long

    With vCombo
        ' si pesionamos las teclas de las flechas sale de la rutina
        
        Select Case vKeyCode

            Case 37 To 40

                Exit Sub

        End Select

        ' verifica que no se presionó la tecla backspace
        
        If vKeyCode <> vbKeyBack Then
            cadena = Mid(.Text, 1, Len(.Text) - .SelLength)
        Else
            'tecla backspace
            
            If cadena <> "" Then
                cadena = Mid(cadena, 1, Len(cadena) - 1)
            End If
        End If

        For i = 0 To .ListCount - 1

            If UCase(cadena) = UCase(Mid(.List(i), 1, Len(cadena))) Then
            
                .ListIndex = i

                Exit For

            End If

        Next

        ' Selecciona
        
        .SelStart = Len(cadena)
        .SelLength = Len(.Text)

        If .ListIndex = -1 Then
            ' color de fondo del combo en caso de que no hay coincidencias
            
            .BackColor = COLOR_NO_ENCONTRADO

            Select Case UCase(vCombo.Name)

                Case "COMBO1"

                    If vIndex = 0 Then
                        VTipoPrendaId = 0
                    End If

            End Select

        Else
            ' Backcolor normal cuando hay coincidencia
            
            .BackColor = COLOR_NORMAL

            Select Case UCase(vCombo.Name)

                Case "COMBO1"

                    If vIndex = 0 Then
                        VTipoPrendaId = .ItemData(.ListIndex)
                    End If

            End Select

        End If

    End With

End Sub

Private Sub combo1_Validate(Index As Integer, Cancel As Boolean)

    If Index = 0 Then 'Tipo de prenda
        Error = False
        Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & VTipoPrendaId & "", mi_conexion, mi_recordset, Error, False)
    
        vFamTipoPrenda = IIf(mi_recordset.EOF, "", Trim(mi_recordset.Fields("Descripcion")))

        If VTipoPrendaId <> 0 And Len(Trim(Combo1(0).Text)) > 0 Then
            If Trim(Combo1(0).Text) Like "*Saco*" Or Trim(Combo1(0).Text) Like "*Chaleco*" Or Trim(Combo1(0).Text) Like "*Abrigo*" Or Trim(Combo1(0).Text) Like "*Gabardina*" Then
                T1(1).Text = vFamTipoPrenda & " Modelo " & T1(0).Text
                Label5.Visible = True
                Combo1(1).Visible = True
                Label6.Visible = False
                Combo1(3).Visible = False
            ElseIf Trim(Combo1(0).Text) Like "*Pantalón*" Or Trim(Combo1(0).Text) Like "*Falda*" Then
                T1(1).Text = vFamTipoPrenda & " Modelo " & T1(0).Text
                Label5.Visible = False
                Combo1(1).Visible = False
                Label6.Visible = True
                Combo1(3).Visible = True
            Else
                T1(1).Text = vFamTipoPrenda & " Modelo " & T1(0).Text
                Label5.Visible = False
                Combo1(1).Visible = False
                Label6.Visible = False
                Combo1(3).Visible = False
            End If
        End If
    End If

End Sub
'
Private Sub FechaBaja_CloseUp()
    SSTTab0.Visible = False
    SSTTab0.Visible = True
End Sub

Private Sub LblBaja_Closeup()
    SSTTab0.Visible = False
    SSTTab0.Visible = True
End Sub

'Private Sub ComboGrid_Click(Index As Integer)
''    If vFilaValidacion = -1 Then
''        TDBGrid1(0).ROW = vFilaActual
''    Else
''        TDBGrid1(0).ROW = vFilaValidacion
''    End If
''
''    With TDBGrid1(0).Splits(0)
''
''        If ComboGrid(Index).ListIndex <> -1 Then
''            If Index = 0 Then 'Tipo de ajustes
''                .Columns(3).Text = ComboGrid(Index).Text
''                .Columns(6).Text = ComboGrid(Index).ItemData(ComboGrid(Index).ListIndex)
''            End If
''        End If
''
''    End With
'End Sub
'
'Private Sub ComboGrid_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
'
''    If vFilaValidacion = -1 Then
''        TDBGrid1(0).ROW = vFilaActual
''    Else
''        TDBGrid1(0).ROW = vFilaValidacion
''    End If
''
''    Select Case KeyCode
''
''        Case 13 'Enter
''            If TDBGrid1(0).col = 3 Then
''                TDBGrid1(0).col = TDBGrid1(0).col + 1
''            End If
''
''            If ComboGrid(Index).Visible Then
''                ComboGrid(Index).Visible = False
''            End If
''    End Select
'End Sub
'
'Private Sub ComboGrid_LostFocus(Index As Integer)
''    vFilaValidacion = -1
'End Sub

Private Sub TDBGrid1_Scroll(Index As Integer, Cancel As Integer)
    '    If ComboGrid(0).Visible Then
    '        ComboGrid_KeyDown 0, 13, 0
    '    End If
End Sub

Private Sub TDBGrid1_BeforeDelete(Index As Integer, Cancel As Integer)

    Dim nElementos

    Select Case Index

        Case 0  'Ficha - Lista de materiales

            If Len(TDBGrid1(Index).Splits(0).Columns(8).value) > 0 Then
                nElementos = UBound(aRegsEliminados0) + 1
                ReDim Preserve aRegsEliminados0(nElementos)

                aRegsEliminados0(nElementos) = TDBGrid1(Index).Splits(0).Columns(8).value
            End If

        Case 1  'Ficha - Piezas de patronaje

            If Len(TDBGrid1(Index).Splits(0).Columns(5).value) > 0 Then
                nElementos = UBound(aRegsEliminados1) + 1
                ReDim Preserve aRegsEliminados1(nElementos)

                aRegsEliminados1(nElementos) = TDBGrid1(Index).Splits(0).Columns(5).value
            End If

    End Select

End Sub

'Private Sub TDBGrid1_AfterColUpdate(Index As Integer, ByVal ColIndex As Integer)
'    'Se utiliza para verificar el dato antes de que se actualice en el grid
'End Sub

Private Sub TDBGrid1_BeforeColUpdate(Index As Integer, _
                                     ByVal ColIndex As Integer, _
                                     OldValue As Variant, _
                                     Cancel As Integer)

    Select Case Index

        Case 0  'Ficha - Lista de Materiales

            With TDBGrid1(Index).Splits(0)

                Select Case ColIndex

                    Case 0 'Numero de material
                        XSQL = "Execute BuscarNoMaterial " & Trim(.Columns(0).Text) & ""
                        Error = False
                        Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
                        
                        If Not mi_recordset.EOF Then
                            XSQL = "Execute BuscarNoMaterialDesactivado " & Trim(.Columns(0).Text) & ""
                            Error = False
                            Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset1, Error, False)
                        
                            If Not mi_recordset1.EOF Then
                                MsgBox "El Nùmero de material ( " & Trim(.Columns(ColIndex).Text) & " ) esta desactivado en el catàlogo de materiales", Box_Exclamacion, "Validación de información"
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue

                                Exit Sub

                            Else
                                .Columns(1).Text = mi_recordset.Fields("CodigoAlmacen")
                                .Columns(2).Text = mi_recordset.Fields("DesMat")
                                .Columns(3).Text = mi_recordset.Fields("ClasificacionMaterial")
                                .Columns(4).Text = mi_recordset.Fields("Tamaño")
                                .Columns(5).Text = mi_recordset.Fields("Mod")
                                .Columns(6).Text = mi_recordset.Fields("DesProceso")
                                
                                If UCase(Trim(mi_recordset.Fields("DesMat"))) Like "TELA*" And UCase(Trim(mi_recordset.Fields("ClasificacionMaterial"))) Like "PRINCIPAL" Then
                                    .Columns(7).Text = IIf(IsNumeric(T2(0).Text), T2(0).Text, "")
                                    SendKeys "{DOWN}", False
                                    SendKeys "{HOME}", False
                                ElseIf UCase(Trim(mi_recordset.Fields("DesMat"))) Like "FORRO*" And UCase(Trim(mi_recordset.Fields("ClasificacionMaterial"))) Like "COMBINACIÓN" Then
                                    .Columns(7).Text = IIf(IsNumeric(T2(1).Text), T2(1).Text, "")
                                    SendKeys "{DOWN}", False
                                    SendKeys "{HOME}", False
                                Else
                                    .Columns(7).Locked = False
                                    TDBGrid1(Index).col = 7
                                End If
                            End If

                        Else
                            MsgBox "El Nùmero de material ( " & Trim(.Columns(ColIndex).Text) & " ) NO se encuentra en el catàlogo de materiales", Box_Exclamacion, "Validación de información"
                            Cancel = 1
                            .Columns(ColIndex).value = OldValue

                            Exit Sub

                        End If

                    Case 7 'Cantidad

                        If Len(Trim(.Columns(ColIndex).Text)) > 0 And Trim(.Columns(ColIndex).Text) > 0 Then
                            If Len(Trim(.Columns(0).Text)) <= 0 Then
                                MsgBox "Primero debe capturar el número de material", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = 0

                                Exit Sub

                            End If
                            
                            If Not IsNumeric(Trim(.Columns(ColIndex).Text)) Then
                                MsgBox "Debe capturar un nùmero vàlido", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = ColIndex

                                Exit Sub

                            End If
                            
                            Trim (.Columns(ColIndex).Text)
                        Else
                            MsgBox "La cantidad debe ser mayor a cero", Box_Exclamacion, "Validación de información"
                            Cancel = 1
                            .Columns(ColIndex).value = OldValue
                        End If
        
                        Exit Sub

                    Case Else

                        Exit Sub

                End Select

            End With

        Case 1  'Ficha - Piezas de patronaje

            With TDBGrid1(Index).Splits(0)

                Select Case ColIndex

                    Case 0 'Numero de material
                        XSQL = "Execute BuscarNoPzaTrazo " & Trim(.Columns(0).Text) & ""
                        Error = False
                        Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
                        
                        If Not mi_recordset.EOF Then
                            XSQL = "Execute BuscarNoPzaTrazoDesactivado " & Trim(.Columns(0).Text) & ""
                            Error = False
                            Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset1, Error, False)
                            
                            If Not mi_recordset1.EOF Then
                                MsgBox "El Numero de Pieza de patronaje ( " & Trim(.Columns(ColIndex).Text) & " ) esta desactivada en el catalogo de piezas de patronaje", Box_Exclamacion, "Validación de información"
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue

                                Exit Sub

                            Else
                                .Columns(1).Text = mi_recordset.Fields("DesPza")
                                TDBGrid1(Index).col = 2
                            End If

                        Else
                            MsgBox "El Numero de Pieza de patronaje ( " & Trim(.Columns(ColIndex).Text) & " ) NO se encuentra en el catalogo de piezas de patronaje", Box_Exclamacion, "Validación de información"
                            Cancel = 1
                            .Columns(ColIndex).value = OldValue

                            Exit Sub

                        End If

                    Case 2 'Cantidad de tela

                        If Len(Trim(.Columns(ColIndex).Text)) > 0 And Trim(.Columns(ColIndex).Text) > 0 Then
                            If Len(Trim(.Columns(0).Text)) <= 0 Then
                                MsgBox "Primero debe capturar el número de Pieza de patronaje", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = 0

                                Exit Sub

                            End If
                        
                            If Not IsNumeric(Trim(.Columns(ColIndex).Text)) Then
                                MsgBox "Debe capturar un nùmero vàlido", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = ColIndex

                                Exit Sub

                            End If
                        
                            Trim (.Columns(ColIndex).Text)
                            '                        Else
                            '                            MsgBox "La cantidad de tela debe ser mayor a cero", Box_Exclamacion, "Validación de información"
                            '                            Cancel = 1
                            '                            .Columns(ColIndex).value = OldValue
                        End If
        
                        Exit Sub

                    Case 3 'Cantidad de forro

                        If Len(Trim(.Columns(ColIndex).Text)) > 0 And Trim(.Columns(ColIndex).Text) > 0 Then
                            If Len(Trim(.Columns(0).Text)) <= 0 Then
                                MsgBox "Primero debe capturar el número de Pieza de patronaje", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = 0

                                Exit Sub

                            End If
                        
                            If Not IsNumeric(Trim(.Columns(ColIndex).Text)) Then
                                MsgBox "Debe capturar un nùmero vàlido", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = ColIndex

                                Exit Sub

                            End If
                        
                            Trim (.Columns(ColIndex).Text)
                            '                        Else
                            '                            MsgBox "La cantidad de forro debe ser mayor a cero", Box_Exclamacion, "Validación de información"
                            '                            Cancel = 1
                            '                            .Columns(ColIndex).value = OldValue
                        End If
        
                        Exit Sub

                    Case 4 'Cantidad de entretela

                        If Len(Trim(.Columns(ColIndex).Text)) > 0 And Trim(.Columns(ColIndex).Text) > 0 Then
                            If Len(Trim(.Columns(0).Text)) <= 0 Then
                                MsgBox "Primero debe capturar el número de Pieza de patronaje", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = 0

                                Exit Sub

                            End If
                        
                            If Not IsNumeric(Trim(.Columns(ColIndex).Text)) Then
                                MsgBox "Debe capturar un nùmero vàlido", Box_Exclamacion, "Validación de información"
        
                                Cancel = 1
                                .Columns(ColIndex).value = OldValue
                                TDBGrid1(Index).col = ColIndex

                                Exit Sub

                            End If
                        
                            Trim (.Columns(ColIndex).Text)
                            '                        Else
                            '                            MsgBox "La cantidad de entretela debe ser mayor a cero", Box_Exclamacion, "Validación de información"
                            '                            Cancel = 1
                            '                            .Columns(ColIndex).value = OldValue
                        End If
        
                        Exit Sub
                        
                    Case Else

                        Exit Sub

                End Select

            End With

    End Select

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim nElementos

    Select Case Index

        Case 0 'Ficha - Lista de Materiales

            With TDBGrid1(Index)

                Select Case KeyCode

                    Case 13 'Enter

                        If .col = 0 Then 'Numero de material
                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                                MsgBox "Debe capturar el número de material", Box_Exclamacion, "Validación de columnas"

                                '.Columns(.col).Text = 0
                                Exit Sub

                            End If

                        ElseIf .col = 7 Then 'Cantidad

                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                                MsgBox "Debe capturar la cantidad", Box_Exclamacion, "Validación de columnas"

                                '.Columns(.col).Text = 0
                                Exit Sub

                            End If
                        End If
                        
                        If .col = 7 Then
                            SendKeys "{DOWN}", False
                            SendKeys "{HOME}", False
                        ElseIf .col = 0 Then
                            .col = 7
                        ElseIf .col >= 1 And .col <= 6 Then
                            .col = .col + 1
                        End If

                    Case 9 'TABULADOR

                        If .col = 7 Then
                            SendKeys "{DOWN}", False
                            SendKeys "{HOME}", False
                        ElseIf .col = 0 Then
                            .col = 7
                        ElseIf .col >= 1 And .col <= 6 Then
                            .col = .col + 1
                        End If

                    Case 32 'Barra espaciadora

                    Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba

                    Case 46 'Del

                        If Len(Trim(mi_recordsetGrid0.Fields("ID"))) > 0 Then
                            If MsgBox("¿ Esta seguro(a) de eliminar el material ( " & mi_recordsetGrid0.Fields("NumMat") & " ) ?", Box_Pregunta, "") = vbYes Then
                                '                                nElementos = UBound(aRegsEliminados0) + 1
                                '                                ReDim Preserve aRegsEliminados0(nElementos)
                                '
                                '                                aRegsEliminados0(nElementos) = mi_recordsetGrid0.Fields("ID")
                                
                                mi_recordsetGrid0.Delete
                                TDBGrid1(Index).Refresh
                            End If

                        Else

                            If Not mi_recordsetGrid0.EOF Then
                                mi_recordsetGrid0.Delete
                                TDBGrid1(Index).Refresh
                            End If
                        End If

                End Select

            End With

        Case 1 'Ficha - Piezas de Patronaje

            With TDBGrid1(Index)

                Select Case KeyCode

                    Case 13 'Enter

                        If .col = 0 Then 'Numero de pieza
                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                                MsgBox "Debe capturar el número de pieza", Box_Exclamacion, "Validación de columnas"

                                '.Columns(.col).Text = 0
                                Exit Sub

                            End If

                            '                        ElseIf .col = 2 Then 'Cantidad de tela
                            '                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                            '                                MsgBox "Debe capturar la cantidad de tela", Box_Exclamacion, "Validación de columnas"
                            '                                '.Columns(.col).Text = 0
                            '                                Exit Sub
                            '                            End If
                            '                        ElseIf .col = 3 Then 'Cantidad de forro
                            '                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                            '                                MsgBox "Debe capturar la cantidad de forro", Box_Exclamacion, "Validación de columnas"
                            '                                '.Columns(.col).Text = 0
                            '                                Exit Sub
                            '                            End If
                            '                        ElseIf .col = 4 Then 'Cantidad de entretela
                            '                            If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                            '                                MsgBox "Debe capturar la cantidad de entretela", Box_Exclamacion, "Validación de columnas"
                            '                                '.Columns(.col).Text = 0
                            '                                Exit Sub
                            '                            End If
                        End If
                        
                        If .col = 4 Then
                            SendKeys "{DOWN}", False
                            SendKeys "{HOME}", False
                        ElseIf .col = 0 Then
                            .col = 2
                        ElseIf .col >= 1 And .col <= 3 Then
                            .col = .col + 1
                        End If

                    Case 9 'TABULADOR

                        If .col = 4 Then
                            SendKeys "{DOWN}", False
                            SendKeys "{HOME}", False
                        ElseIf .col = 0 Then
                            .col = 2
                        ElseIf .col >= 1 And .col <= 3 Then
                            .col = .col + 1
                        End If

                    Case 32 'Barra espaciadora

                    Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba

                    Case 46 'Del

                        If Len(Trim(mi_recordsetGrid1.Fields("ID"))) > 0 Then
                            If MsgBox("¿ Esta seguro(a) de eliminar la pieza de patronaje ( " & mi_recordsetGrid1.Fields("NumPza") & " ) ?", Box_Pregunta, "") = vbYes Then
                                'nElementos = UBound(aRegsEliminados1) + 1
                                'ReDim Preserve aRegsEliminados1(nElementos)

                                'aRegsEliminados1(nElementos) = mi_recordsetGrid1.Fields("ID")
                                
                                mi_recordsetGrid1.Delete
                                TDBGrid1(Index).Refresh
                            End If

                        Else

                            If Not mi_recordsetGrid1.EOF Then
                                mi_recordsetGrid1.Delete
                                TDBGrid1(Index).Refresh
                            End If
                        End If

                End Select

            End With

    End Select
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, ""
    Err.Clear
End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case Index

        Case 0  'Ficha - Lista de Materiales

            Select Case TDBGrid1(Index).col

                Case 0 'Nùmero Material

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

                Case 7 'Cantidad

                    If UCase(Trim(mi_recordsetGrid0.Fields("DesMat"))) Like "TELA*" And UCase(Trim(mi_recordsetGrid0.Fields("ClasificacionMaterial"))) Like "PRINCIPAL" Then
                        KeyAscii = 0

                        Exit Sub

                    ElseIf UCase(Trim(mi_recordsetGrid0.Fields("DesMat"))) Like "FORRO*" And UCase(Trim(mi_recordsetGrid0.Fields("ClasificacionMaterial"))) Like "COMBINACIÓN" Then
                        KeyAscii = 0

                        Exit Sub

                    End If
                
                    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 46) Or (KeyAscii = 8) Then  'admite solo números, punto, Back Space
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

            End Select

        Case 1  'Ficha - Piezas de Patronaje

            Select Case TDBGrid1(Index).col

                Case 0 'Nùmero Pieza

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

                Case 2, 3, 4 'Cantidad Tela, Cantidad Forro, Cantida Entretela

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

            End Select
    End Select

End Sub

'Private Sub TDBGrid1_RowColChange(Index As Integer, LastRow As Variant, ByVal LastCol As Integer)
'    'vFilaActual = TDBGrid1(0).ROW
'
'
'            '    For xConta = ComboGrid.LBound To ComboGrid.UBound
'            '        ComboGrid(xConta).Visible = False
'            '    Next
'
'            '    If TDBGrid1(0).col = 3 Then 'Tipo de ajustes
'            '        Call MueveCombo(0)
'            '    End If
'
'
'                        'Validación "C" = Compostura, "R" = Recompostura
'            '            If Trim$(.Fields("Folio")) = Trim$(vFolio) And Trim$(.Fields("Modelo")) = Trim$(vModelo) And _
'            '               Trim$(.Fields("CveTela")) = Trim$(vCveTela) Then
'            '                'Trim(.Columns(0).Text) = "R"
'            '                TDBGrid1(0).MoveLast
'            '                TDBGrid1(Index) = LastRow
'            '                TDBGrid1(Index).Columns(0).Text = "R"
'            '            Else
'            '                'Trim(.Columns(0).Text) = "C"
'            '                TDBGrid1(0).MoveLast
'            '                TDBGrid1(Index) = LastRow
'            '                TDBGrid1(0).Columns(0).Text = "C"
'            '
'            '            End If
'
'
'
'
'End Sub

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

                Case 0 To 0

                    If vEsnuevo Then
                        If SSTTab0.Tab = 0 Then
                            If T1(2).Enabled Then
                                T1(2).SetFocus
                            End If

                        ElseIf SSTTab0.Tab = 1 Then

                            If T3(0).Enabled Then
                                T3(0).SetFocus
                            End If
                        End If

                    Else

                        If Len(Trim$(T1(0).Text)) > 0 Then
                            If Consultar Then 'Busca la el numero de modelo en la base de datos
                                If SSTTab0.Tab = 0 Then
                                    If T1(2).Enabled Then
                                        T1(2).SetFocus
                                    End If

                                ElseIf SSTTab0.Tab = 1 Then

                                    If T3(0).Enabled Then
                                        T3(0).SetFocus
                                    End If
                                End If
                                
                                Boton(0).Enabled = True
                                Boton(1).Enabled = False
                                Boton(2).Enabled = True
                                Boton(3).Enabled = True
                                Boton(4).Enabled = True
                                Boton(5).Enabled = True
                            Else

                                MsgBox "La prenda que busca No Existe." & _
                                Chr(10) & Chr(10) & _
                                "Favor de verificar", Box_Error, "Búsqueda de prendas"
                                ValoresIniciales
                                Controles1 False
                                T1(0).SetFocus
                        
                        End If

                    Else
                        MsgBox "Es indispensable que digite el número de prenda a buscar.", Box_Informacion, "Búsqueda de prendas"
                        ValoresIniciales
                        Controles1 False
                        T1(0).SetFocus
                    End If
                End If

                'Case 2 To 3
                '    T1(Index + 1).SetFocus
            Case 2
                T1(4).SetFocus

            Case 4
                T1(3).SetFocus

                '                Case 3
                '                    T2(0).SetFocus
            Case 5
                  
        End Select

    Case Else

        Select Case Index

            Case 0

                If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                    If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                        KeyAscii = 0
                    End If
                End If

            Case Else
                KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres

                If KeyAscii = 27 Then
                    ValoresIniciales
                    Controles1 False
                    T1(0).SetFocus
                End If

        End Select
End Select

End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)
        .SetSelection 0, Len(T2(Index).Text)
        '.SelStart = Len(.Text)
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
End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0
                    T2(Index + 1).SetFocus

                Case 1
                    T1(2).SetFocus
            End Select
    End Select

End Sub

Private Sub T3_GotFocus(Index As Integer)

    With T3(Index)
        '.SetSelection 0, Len(T3(Index).Text)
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

'Private Sub T3_KeyPress(Index As Integer, KeyAscii As Integer)
'    Select Case KeyAscii
'        Case 13 'realiza los saltos entre los text´s box´s
'            Select Case Index
'                Case 0
'                    T3(Index + 1).SetFocus
'                Case 1
'                    T1(0).SetFocus
'            End Select
'    End Select
'End Sub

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
    
    vsFechaHoy = FechaHoraActual
    vsFechaHoy = Left$(vsFechaHoy, Len(vsFechaHoy) - 9)
    vsFechaHoy = Right$(vsFechaHoy, Len(vsFechaHoy) - 6) & "/" & Mid$(vsFechaHoy, 5, 2) & "/" & Left$(vsFechaHoy, Len(vsFechaHoy) - 4)
  
    ReDim aRegsEliminados0(0)
    ReDim aRegsEliminados1(0)
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    ConfiguraGrid 0, , , False, False
    ConfiguraGrid 1, , , False, False
    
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

    Set CataPrendas = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    Erase aRegsEliminados0
    ReDim aRegsEliminados0(0)

    Erase aRegsEliminados1
    ReDim aRegsEliminados1(0)

    VTipoPrendaId = 0
    vFamTipoPrenda = ""
    vFilaValidacion = -1
    
    '***************************************************
    'Formulario y pestaña "Datos Gnerales"
      
    For xConta = Prenda.LBound To Prenda.UBound
        Prenda(xConta).Picture = LoadPicture()
    Next
    
    For xConta = Check1.LBound To Check1.UBound
        Check1(xConta).value = 0
    Next
    
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
    Next
    
    For xConta = T3.LBound To T3.UBound
        T3(xConta).Text = ""
    Next
    Me.Option1(1).value = False
    Me.Option1(0).value = False
         LblFechaMuestra(1).Visible = False
    Text1.Visible = False
    BtnEmail.Visible = False
                TxtCategoria = ""
            TxtPrecioProduccion = 0
            TxtPrecioMuestra = 0

    LlenaCombo1 0 'Tipo de prenda
    LlenaCombo1 1 'Tipo de largo
    LlenaCombo1 2 'Clave Ruta
    LlenaCombo1 3 'Clave Prenda Prod.
    
    '***************************************************
    'Ficha Lista de Materiales
    
    RecordsetDesconectado 0
    Set TDBGrid1(0).DataSource = mi_recordsetGrid0
   
    '***************************************************
    'Ficha Pieza de Patronaje
    
    RecordsetDesconectado 1
    Set TDBGrid1(1).DataSource = mi_recordsetGrid1
   
    '***************************************************
    
    SSTTab0.Tab = 0
    vEsnuevo = False
    
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    SSTTab0.Enabled = Activar
    
    '***************************************************
    'Formulario y pestaña "Datos Gnerales"
    
    For xConta = Prenda.LBound To Prenda.UBound
        Prenda(xConta).Enabled = Activar
    Next
    
    For xConta = Check1.LBound To Check1.UBound
        Check1(xConta).Enabled = Activar
    Next
    
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
    
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Enabled = Activar
        T2(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T2(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
    
    For xConta = T3.LBound To T3.UBound
        T3(xConta).Enabled = Activar
        T3(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T3(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
    
    For xConta = TDBGrid1.LBound To TDBGrid1.UBound
        TDBGrid1(xConta).Enabled = Activar
    Next
    
    '***************************************************
    
    'T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
    T1(0).Enabled = True
    T1(1).Enabled = False
    Combo1(1).Visible = False: Label5.Visible = False
    Combo1(3).Visible = False: Label6.Visible = False
    FechaBaja.Visible = False
    FechaBaja.value = vsFechaHoy
    FechaMuestra.value = vsFechaHoy
    
    
    Boton(0).Enabled = False
    Boton(1).Enabled = True
    Boton(2).Enabled = False
    Boton(3).Enabled = False
    Boton(4).Enabled = False
    Boton(5).Enabled = True
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Tipo de prenda
        VTipoPrendaId = 0
        xQuery = "Execute ComboFamPrendas"
    ElseIf pIndice = 2 Then 'Clave Ruta
        xQuery = "Execute Consulta512"
    End If

    With Combo1(pIndice)
        .Clear
        
        Select Case pIndice

            Case 1 'Tipo de largo
                .AddItem "Corto"
                .AddItem "Largo"
                .AddItem "ExCorto"
                .AddItem "ExLargo"
                .AddItem "Regular"
                .AddItem "."

            Case 3 'Clave Prenda Prod.
                .AddItem "Refilado"
                .AddItem "No Refilado"
        End Select
        
        Select Case pIndice

            Case 0, 2 'Tipo de prenda, Clave ruta
                Error = False
                Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

                If Not mi_recordset.EOF Then

                    Do While Not mi_recordset.EOF

                        Select Case pIndice

                            Case 0 'Tipo de prenda
                                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                            Case 2 'Clave Ruta
                                .AddItem Trim$(mi_recordset.Fields("Ruta"))
                        End Select
                        
                        mi_recordset.MoveNext
                    Loop

                End If
        
                mi_recordset.Close
                Set mi_recordset = Nothing
        End Select

    End With

End Sub

Private Sub Nuevo()

    Dim vPrenda As Variant

    Dim vDibujo As String
    
    vPrenda = Trim$(T1(0).Text)
    
    ValoresIniciales
    Controles1 True
    vEsnuevo = True
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    Boton(2).Enabled = False
    Boton(3).Enabled = True
    Boton(4).Enabled = True
    Boton(5).Enabled = True

    '**************************************************************************************
    
    vDibujo = Trim(Cad_imagenes) & Dir(Trim(Cad_imagenes) & vPrenda & "-F.*")

    If buscar_archivo(vDibujo) Then
        Prenda(0).PaintPicture LoadPicture(vDibujo), 0, 0, Prenda(0).ScaleWidth, Prenda(0).ScaleHeight
    Else
        MsgBox "No hay dibujo FRENTE para la prenda " & vPrenda & ", verifique que exista el dibujo en la ruta:" & Chr(10) & Chr(10) & Cad_imagenes, Box_Error, "Bùsqueda dibujo de prenda"
        Prenda(0).Picture = LoadPicture()
    End If
    
    vDibujo = Trim(Cad_imagenes) & Dir(Trim(Cad_imagenes) & vPrenda & "-T.*")

    If buscar_archivo(vDibujo) Then
        Prenda(1).PaintPicture LoadPicture(vDibujo), 0, 0, Prenda(1).ScaleWidth, Prenda(1).ScaleHeight
    Else
        MsgBox "No hay dibujo TRASERO para la prenda " & vPrenda & ", verifique que exista el dibujo en la ruta:" & Chr(10) & Chr(10) & Cad_imagenes, Box_Error, "Bùsqueda dibujo de prenda"
        Prenda(1).Picture = LoadPicture()
    End If
    
    '**************************************************************************************
    'Ficha Lista de materiales

    'Crea un recordset desconectado y establece la conexion con el grid
    
    RecordsetDesconectado 0
    NuevainformacionGrid 0
    Set TDBGrid1(0).DataSource = mi_recordsetGrid0
    
    '**************************************************************************************
    'Ficha Piezas de Patronaje

    'Crea un recordset desconectado y establece la conexion con el grid
    
    RecordsetDesconectado 1
    NuevainformacionGrid 1
    Set TDBGrid1(1).DataSource = mi_recordsetGrid1
    
    '**************************************************************************************
    
    SSTTab0.Tab = 0
    T1(0).Text = vPrenda
    
    If Len(Trim$(T1(0).Text)) > 0 Then
        T1(2).SetFocus
    Else
        T1(0).SetFocus
    End If

End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim DibujoFrente  As String

    Dim DibujoTrasero As String

    Dim CvePrendaProd As Integer

    TDBGrid1_Scroll 0, 0 'Permite ocultar los controles adicionales del grid
    TDBGrid1_Scroll 1, 0 'Permite ocultar los controles adicionales del grid

    If Not ValidaCampos Then

        Exit Sub

    End If
    
    '***********************************************************************
    
    T2(0).Text = Replace(T2(0).Text, ",", ".")
    T2(1).Text = Replace(T2(1).Text, ",", ".")
    
    If Len(Trim(Combo1(1).Text)) <= 0 Then
        Combo1(1).Text = "."
    End If

    If Len(Trim(Combo1(2).Text)) <= 0 Then
        Combo1(2).Text = 1
    End If

    If Combo1(0).Text Like "*Saco*" Then
        CvePrendaProd = 1
    ElseIf Combo1(0).Text Like "*Chaleco*" Then
        CvePrendaProd = 3
    ElseIf Combo1(0).Text Like "*Blusa*" Then
        CvePrendaProd = 5
    ElseIf Combo1(0).Text Like "*Pantalón*" Or Combo1(0).Text Like "*Pantalon*" Then

        If Combo1(3).Text = "Refilado" Then
            CvePrendaProd = 6
        ElseIf Combo1(3).Text = "No Refilado" Then
            CvePrendaProd = 7
        Else
            CvePrendaProd = 6
        End If

    ElseIf Combo1(0).Text Like "*Falda*" Then

        If Combo1(3).Text = "Refilado" Then
            CvePrendaProd = 8
        ElseIf Combo1(3).Text = "No Refilado" Then
            CvePrendaProd = 9
        Else
            CvePrendaProd = 8
        End If

    ElseIf Combo1(0).Text Like "*Abrigo*" Then
        CvePrendaProd = 10
    ElseIf Combo1(0).Text = "Camisa*" Then
        CvePrendaProd = 12
    Else
        CvePrendaProd = 0
    End If
    
    '***********************************************************************
    
    If vEsnuevo Then
        Error = False
        Call usersesion.Consulta("Execute BuscarPrenda1 '" & Trim$(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)
        
        If Not mi_recordset.EOF Then
            MsgBox "La prenda " & Trim$(T1(0).Text) & " YA existe en el cátalogo, NO es posible grabar la información.", Box_Exclamacion, "Búsqueda de prendas"

            Exit Sub

        Else

            '*****************************************************************
            'Fichas - Datos Generales y Datos de Confección

            DibujoFrente = Cad_imagenes & Trim(T1(0).Text) & "-F.jpg"
            DibujoTrasero = Cad_imagenes & Trim(T1(0).Text) & "-T.jpg"

            xQuery = "Execute AgregarPrenda "
            xQuery = xQuery & "'" & T1(0).Text & "',"
            xQuery = xQuery & "'" & T1(1).Text & "',"
            xQuery = xQuery & "'" & T1(2).Text & "',"
            xQuery = xQuery & "'" & T1(4).Text & "',"
            xQuery = xQuery & "'" & DibujoFrente & "',"
            xQuery = xQuery & "'" & DibujoTrasero & "',"
            xQuery = xQuery & "'" & T1(3).Text & "',"
            xQuery = xQuery & "" & T2(0).Text & ","
            xQuery = xQuery & "" & T2(1).Text & ","
            xQuery = xQuery & "'" & T3(0).Text & "',"
            xQuery = xQuery & "'" & T3(1).Text & "',"
            xQuery = xQuery & "" & Combo1(2).Text & ","
            xQuery = xQuery & "'" & Combo1(1).Text & "',"
            xQuery = xQuery & "" & CvePrendaProd & ","
            xQuery = xQuery & "" & VTipoPrendaId & ","
            xQuery = xQuery & "'" & vFamTipoPrenda & "',"
            xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
            xQuery = xQuery & "'S',"
            xQuery = xQuery & "" & oUsuario.UsuarioId & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
            '*****************************************************************
            'Ficha - Lista de Materiales
            
            registro = registro + GuardarGrid(0)
            
            '*****************************************************************
            'Ficha - Lista de piezas de patronaje
            
            registro = registro + GuardarGrid(1)
            
            '*****************************************************************
            
            If registro > 0 Then
                MsgBox "Se ha agregado el registro", Box_Informacion
                vEsnuevo = False
            End If
        End If

    Else

        If Check1(1).value = 0 Then 'Si es una prenda que NO este dada de baja (inactiva)
            '*****************************************************************
            'Fichas - Datos Generales y Datos de Confección
'           If Check1(2).value = 1 Then
'           xQuery = "Exec ActualizarPrenda2 "
'           xQuery = xQuery & "'" & T1(0).Text & "',"
'           xQuery = xQuery & "'" & Label3 & "',"
'           xQuery = xQuery & "'" & Format(FechaMuestra.value, "dd/mm/yyyy") & "'"
'
'            Error = False
'            registro = 0
'            Set mi_comando = Nothing
'            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
'
'            '*****************************************************************
'            'Ficha - Lista de Materiales
'            registro = registro + GuardarGrid(0)
'            '*****************************************************************
'            'Ficha - Lista de Piezas de patronaje
'
'            registro = registro + GuardarGrid(1)
'
'            '*****************************************************************
'
'
'            If registro > 0 Then
'                MsgBox "La Muestra Física ha sido registrada", Box_Informacion
'            End If
'
'            End If
'
'

            xQuery = "Execute ActualizarPrenda2 "
            xQuery = xQuery & "'" & T1(0).Text & "',"
            xQuery = xQuery & "'" & T1(1).Text & "',"
            xQuery = xQuery & "'" & T1(2).Text & "',"
            xQuery = xQuery & "'" & T1(3).Text & "',"
            xQuery = xQuery & "'" & T1(4).Text & "',"
            xQuery = xQuery & "" & T2(0).Text & ","
            xQuery = xQuery & "" & T2(1).Text & ","
            xQuery = xQuery & "'" & T3(0).Text & "',"
            xQuery = xQuery & "'" & T3(1).Text & "',"
            xQuery = xQuery & "" & Combo1(2).Text & ","
            xQuery = xQuery & "'" & Combo1(1).Text & "',"
            xQuery = xQuery & "'0',"
            xQuery = xQuery & "" & CvePrendaProd & ","
            xQuery = xQuery & "" & VTipoPrendaId & ","
            xQuery = xQuery & "'" & vFamTipoPrenda & "',"
            xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
            xQuery = xQuery & "'" & Label3(0) & "',"
            xQuery = xQuery & "'" & Format(FechaMuestra.value, "dd/mm/yyyy") & "',"
            xQuery = xQuery & "'" & Text1.Text & "',"
            xQuery = xQuery & "" & oUsuario.UsuarioId & ""
    
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
            '*****************************************************************
            'Ficha - Lista de Materiales
            
            registro = registro + GuardarGrid(0)
            
            '*****************************************************************
            'Ficha - Lista de Piezas de patronaje
            
            registro = registro + GuardarGrid(1)
            
            '*****************************************************************
            
            If registro > 0 Then
                MsgBox "La prenda ha sido Desactivada / Activada", Box_Informacion
            End If

        Else 'Si es una prenda dada de baja
            '*****************************************************************
            'Fichas - Datos Generales y Datos de Confección
        
            xQuery = "Execute BajaPrenda "
            xQuery = xQuery & "'" & T1(0).Text & "',"
            xQuery = xQuery & "'" & T1(1).Text & "',"
            xQuery = xQuery & "'" & T1(2).Text & "',"
            xQuery = xQuery & "'" & T1(3).Text & "',"
            xQuery = xQuery & "'" & T1(4).Text & "',"
            xQuery = xQuery & "" & T2(0).Text & ","
            xQuery = xQuery & "" & T2(1).Text & ","
            xQuery = xQuery & "'" & T3(0).Text & "',"
            xQuery = xQuery & "'" & T3(1).Text & "',"
            xQuery = xQuery & "" & Combo1(2).Text & ","
            xQuery = xQuery & "'" & Combo1(1).Text & "',"
            xQuery = xQuery & "" & CvePrendaProd & ","
            xQuery = xQuery & "" & VTipoPrendaId & ","
            xQuery = xQuery & "'" & vFamTipoPrenda & "',"
            xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
            xQuery = xQuery & "'" & Format(FechaBaja.value, "dd/mm/yyyy") & "',"
            xQuery = xQuery & "" & oUsuario.UsuarioId & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
            '*****************************************************************
            'Ficha - Lista de Materiales
            
            registro = registro + GuardarGrid(0)
            
            '*****************************************************************
            'Ficha - Lista de Materiales
            
            registro = registro + GuardarGrid(1)
            
            '*****************************************************************
        
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", Box_Informacion
            End If
        End If
    End If

    ValoresIniciales
    Controles1 False
    T1(0).SetFocus

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    xMsjValidacion = ""

    'Valida la información del formulario

    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No. Prenda"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If

    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Prenda"

        If T1(1).Enabled Then
            SSTTab0.Tab = 0
            T1_GotFocus 1
            T1(1).SetFocus
        End If

    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Detalle de la prenda"

        If T1(3).Enabled Then
            SSTTab0.Tab = 0
            T1_GotFocus 3
            T1(3).SetFocus
        End If

    ElseIf Not IsNumeric(Trim(T2(0).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No es un valor númerico en consumo tela"

        If T2(0).Enabled Then
            SSTTab0.Tab = 0
            T2(0).Text = 0
            T2_GotFocus 0
            T2(0).SetFocus
        End If

    ElseIf Not IsNumeric(Trim(T2(1).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No es un valor númerico en consumo forro"

        If T2(1).Enabled Then
            SSTTab0.Tab = 0
            T2(1).Text = 0
            T2_GotFocus 1
            T2(1).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (VTipoPrendaId = 0) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Tipo de Prenda"
        Combo1(0).SetFocus

    ElseIf (Combo1(1).Visible And Len(Trim(Combo1(1).Text)) <= 0) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Tipo de Largo"
        SSTTab0.Tab = 0
        Combo1(1).SetFocus

    ElseIf (Combo1(3).Visible And Len(Trim(Combo1(3).Text)) <= 0) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Cve. Prenda Prod."
        SSTTab0.Tab = 0
        Combo1(3).SetFocus

    ElseIf Not buscar_archivo(Cad_imagenes & Trim(T1(0).Text) & "-F.jpg") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No hay dibujo FRENTE para la prenda " & Trim(T1(0).Text) & ", verifique que exista el dibujo en la ruta:" & Chr(10) & Chr(10) & Cad_imagenes
        SSTTab0.Tab = 0

    ElseIf Not buscar_archivo(Cad_imagenes & Trim(T1(0).Text) & "-T.jpg") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No hay dibujo TRASERO para la prenda " & Trim(T1(0).Text) & ", verifique que exista el dibujo en la ruta:" & Chr(10) & Chr(10) & Cad_imagenes
        SSTTab0.Tab = 0

    ElseIf Len(Trim(T3(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Detalle de Confección"

        If T3(0).Enabled Then
            SSTTab0.Tab = 1
            T3_GotFocus 0
            T3(0).SetFocus
        End If

    ElseIf Len(Trim(T3(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Marcadores"

        If T3(1).Enabled Then
            SSTTab0.Tab = 1
            T3_GotFocus 1
            T3(1).SetFocus
        End If

    Else
        '***********************************************************************************************
        'Ficha - Lista de Materiales
        
        With mi_recordsetGrid0
            .MoveFirst
    
            If Not .EOF And .RecordCount = 1 And Len(Trim$(.Fields("NumMat"))) <= 0 And Len(Trim$(.Fields("ID"))) <= 0 Then
                xMsjValidacion = "Es indispensable definir un material para la prenda " & Trim(T1(0).Text)
                SSTTab0.Tab = 2
                GoTo salto
            End If
            
            Do While Not .EOF
                vFilaValidacion = TDBGrid1(0).ROW
                 
                If Len(Trim$(.Fields("NumMat"))) > 0 Or Len(Trim$(.Fields("Cantidad"))) > 0 Then
                    If Len(Trim$(.Fields("NumMat"))) <= 0 Then 'Nùmero Material
                        xMsjValidacion = "Falta capturar el Nùmero de Material"
                        SSTTab0.Tab = 2
                        TDBGrid1(0).col = 0
                        GoTo salto
                    End If

                    If Len(Trim$(.Fields("Cantidad"))) <= 0 Or IIf(Len(Trim$(.Fields("Cantidad"))) <= 0, 0, Trim$(.Fields("Cantidad"))) = 0 Then 'Cantidad
                        xMsjValidacion = "Falta capturar la cantidad"
                        SSTTab0.Tab = 2
                        TDBGrid1(0).col = 6
                        GoTo salto
                    End If
                    
                    'Valida si el material esta activo
                    
                    XSQL = "Execute BuscarNoMaterialDesactivado " & Trim$(.Fields("NumMat")) & ""
                    Error = False
                    Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
                    
                    If Not mi_recordset.EOF Then
                        xMsjValidacion = "El nùmero de material ( " & Trim$(.Fields("NumMat")) & " ) NO esta activo en el catàlogo de materiales," & " modifiquelo o eliminelo"
                        SSTTab0.Tab = 2
                        TDBGrid1(0).col = 0
                        GoTo salto
                    End If
                End If
                
                .MoveNext
            Loop
            
            vFilaValidacion = -1
        End With
    
        '***********************************************************************************************
        'Ficha - Piezas de Patronaje
    
        With mi_recordsetGrid1
            .MoveFirst
            
            If Not .EOF And .RecordCount = 1 And Len(Trim$(.Fields("NumPza"))) <= 0 And Len(Trim$(.Fields("ID"))) <= 0 Then
                xMsjValidacion = "Es indispensable definir una pieza de patronaje para la prenda " & Trim(T1(0).Text)
                SSTTab0.Tab = 3
                GoTo salto
            End If
            
            Do While Not .EOF
                vFilaValidacion = TDBGrid1(0).ROW
                 
                If Len(Trim$(.Fields("NumPza"))) > 0 Or Len(Trim$(.Fields("CanTel"))) > 0 Or Len(Trim$(.Fields("CanFor"))) > 0 Or Len(Trim$(.Fields("CanEnt"))) > 0 Then
                    If Len(Trim$(.Fields("NumPza"))) <= 0 Then 'Numero de pieza de patronaje
                        xMsjValidacion = "Falta capturar el nùmero pieza"
                        SSTTab0.Tab = 3
                        TDBGrid1(0).col = 0
                        GoTo salto
                    End If
                    
                    If (Len(Trim$(.Fields("CanTel"))) <= 0 And Len(Trim$(.Fields("CanFor"))) <= 0 And Len(Trim$(.Fields("CanEnt"))) <= 0) Or (IIf(Len(Trim$(.Fields("CanTel"))) <= 0, 0, Trim$(.Fields("CanTel"))) = 0 And IIf(Len(Trim$(.Fields("CanFor"))) <= 0, 0, Trim$(.Fields("CanFor"))) = 0 And IIf(Len(Trim$(.Fields("CanEnt"))) <= 0, 0, Trim$(.Fields("CanEnt"))) = 0) Then
                        xMsjValidacion = "Es indipensable capturar la cantidad de tela, Forro o Entretela."
                        SSTTab0.Tab = 3
                        TDBGrid1(0).col = 2
                        GoTo salto
                    End If
                    
                    'Valida si la pieza d patronaje esta activa
                    
                    XSQL = "Execute BuscarNoPzaTrazoDesactivado " & Trim$(.Fields("NumPza")) & ""
                    Error = False
                    Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
                    
                    If Not mi_recordset.EOF Then
                        xMsjValidacion = "El nùmero de Pieza de patronaje ( " & Trim$(.Fields("NumPza")) & " ) esta desactivada en el catalogo de piezas de patronaje," & " modifiquela o eliminela"
                        SSTTab0.Tab = 3
                        TDBGrid1(0).col = 0
                        GoTo salto
                    End If
                End If
                
                .MoveNext
            Loop
            
            vFilaValidacion = -1
        End With
        
        '***********************************************************************************************
    End If

salto:

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Function Consultar() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarPrenda1 '" & T1(0).Text & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            '            Erase aRegsEliminados0
            '            ReDim aRegsEliminados0(0)
            '
            '            Erase aRegsEliminados1
            '            ReDim aRegsEliminados1(0)
        
            Controles1 True
            T1(0).Enabled = False
            Consultar = True
            
            '*****************************************************************
            'Ficha - Datos Generales
            
            T1(1).Text = .Fields("DesPrenda")
            T1(2).Text = .Fields("NotaEspecial")
            T1(3).Text = .Fields("DetPrenda")
            T1(4).Text = .Fields("ModeloBoton")

            T2(0).Text = .Fields("ConsTela")
            T2(1).Text = .Fields("ConsForro")
            If IsNull(Trim(.Fields("Categoria"))) Then
            TxtCategoria.Text = ""
            Else
            TxtCategoria.Text = .Fields("Categoria")
            End If

            
       
            TxtPrecioProduccion = .Fields("PrecioMProd")
            TxtPrecioMuestra = .Fields("PrecioMMue")
            

            Check1(0).value = IIf(.Fields("ImprimirEtiquetas") = "S", vbChecked, vbUnchecked)
            Check1(1).value = IIf(.Fields("FechaBaja") = "0", vbUnchecked, vbChecked)
'            FechaBaja.Visible = IIf(.Fields("FechaBaja") = "0", False, True)
            FechaBaja.value = IIf(.Fields("FechaBaja") = "0", vsFechaHoy, .Fields("FechaBaja"))
            Check1(2).value = IIf(.Fields("FechaRecMue") = "0", vbUnchecked, vbChecked)
            FechaMuestra.Visible = IIf(.Fields("FechaRecMue") = "0", False, True)
            FechaMuestra.value = IIf(.Fields("FechaRecMue") = "0", vsFechaHoy, .Fields("FechaRecMue"))
            Label3(1) = .Fields("StatuRecMue")
            
             If Label3(1) = "R" Then
            Option1(0).value = True
            Text1.Locked = False
            End If
            
               If Label3(1) = "D" Then
            Option1(1).value = True
            Text1.Locked = True
            
            
            End If
            Text1.Text = .Fields("Devolucion")

            If buscar_archivo(.Fields("DibujoFrente")) Then
                Prenda(0).PaintPicture LoadPicture(.Fields("DibujoFrente")), 0, 0, Prenda(0).ScaleWidth, Prenda(0).ScaleHeight
            Else
                Prenda(0).Picture = LoadPicture()
            End If

            If buscar_archivo(.Fields("DibujoEspalda")) Then
                Prenda(1).PaintPicture LoadPicture(.Fields("DibujoEspalda")), 0, 0, Prenda(1).ScaleWidth, Prenda(1).ScaleHeight
            Else
                Prenda(1).Picture = LoadPicture()
            End If
            
            VTipoPrendaId = .Fields("FamPrendaId")
            vFamTipoPrenda = mi_recordset.Fields("TipoPrenda")
            
            Combo1(0).Text = mi_recordset.Fields("FamPrenda")
            Combo1(1).Text = .Fields("TipoLargo")
            Combo1(2).Text = .Fields("CveRuta")
            
            If Trim(Combo1(0).Text) Like "*Saco*" Or Trim(Combo1(0).Text) Like "*Chaleco*" Or Trim(Combo1(0).Text) Like "*Abrigo*" Or Trim(Combo1(0).Text) Like "*Gabardina*" Then
                Label5.Visible = True
                Combo1(1).Visible = True
            Else
                Label5.Visible = False
                Combo1(1).Visible = False
            End If

            If Combo1(0).Text Like "*Pantalón*" Or Combo1(0).Text Like "*Pantalon*" Then
                If .Fields("CvePrenda") = 6 Then
                    Combo1(3).Text = "Refilado"
                    Label6.Visible = True
                    Combo1(3).Visible = True
                ElseIf .Fields("CvePrenda") = 7 Then
                    Combo1(3).Text = "No Refilado"
                    Label6.Visible = True
                    Combo1(3).Visible = True
                Else
                    Combo1(3).Text = "Refilado"
                    Label6.Visible = True
                    Combo1(3).Visible = True
                End If

            ElseIf Combo1(0).Text Like "*Falda*" Then

                If .Fields("CvePrenda") = 8 Then
                    Combo1(3).Text = "Refilado"
                    Label6.Visible = True
                    Combo1(3).Visible = True
                ElseIf .Fields("CvePrenda") = 9 Then
                    Combo1(3).Text = "No Refilado"
                    Label6.Visible = True
                    Combo1(3).Visible = True
                Else
                    Combo1(3) = "Refilado"
                    Label6.Visible = False
                    Combo1(3).Visible = False
                End If
            End If

            '*****************************************************************
            'Ficha - Datos de Confección

            T3(0).Text = .Fields("DetConfec")
            T3(1).Text = .Fields("Marcadores")
            
            '*****************************************************************
            'Ficha Lista de materiales

            'Crea un recordset desconectado y establece la conexion con el grid
            
            RecordsetDesconectado 0
            MuestraInformacionGrid 0
            Set TDBGrid1(0).DataSource = mi_recordsetGrid0
            
            '*****************************************************************
            'Ficha Piezas de Patronaje

            'Crea un recordset desconectado y establece la conexion con el grid
            
            RecordsetDesconectado 1
            MuestraInformacionGrid 1
            Set TDBGrid1(1).DataSource = mi_recordsetGrid1
            
            '*****************************************************************
        Else
            Consultar = False
        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
    Consultar = False
End Function

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Verifica si la prenda existe en alguna captura de pedidos (Tabla TpedxMod)
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ValidarPrendaCapturaPedido '" & T1(0).Text & "'", mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        MsgBox "No se puede eliminar permanentemente la Prenda " & T1(0).Text & " porque esta asociada con algùn pedido.", Box_Error, "Eliminación de prenda"

        Exit Sub

    Else

        If MsgBox("¿ Esta seguro(a) de eliminar permanentemente la prenda " & T1(0).Text & " ?", Box_Pregunta, "Eliminación de prenda") = vbNo Then

            Exit Sub

        End If
    
        xQuery = "Execute EliminarPrenda '" & T1(0).Text & "'"
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha eliminado permanentemente la prenda " & T1(0).Text & "", Box_Informacion, "Eliminación de prenda"
            ValoresIniciales
            Controles1 False
            T1(0).SetFocus
        Else
            MsgBox "No fue eliminada permanentemente la prenda " & T1(0).Text & "", Box_Error, "Eliminación de prenda"
        End If
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub Copiar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vNvoMod       As String

    Dim ImagenOrigen  As String

    Dim ImagenDestino As String
    
    If MsgBox("¿ Esta seguro(a) de realizar copia de la prenda " & T1(0).Text & " ?", Box_Pregunta, "Copia de prenda") = vbNo Then

        Exit Sub

    End If
    
    Set oCapMod = New cCapturaModelo

    oCapMod.TituloVentana = ""
    oCapMod.Titulo = "Capture nuevo número de prenda."
    oCapMod.Texto = ""
    CapturaMod.Show vbModal
    vNvoMod = oCapMod.Texto

    Set oCapMod = Nothing 'Quita el objeto de la memoria

    If Len(Trim$(vNvoMod)) > 0 Then
        Error = False
        Call usersesion.Consulta("Execute BuscarPrenda1 '" & vNvoMod & "'", mi_conexion, mi_recordset, Error, False)
        
        With mi_recordset

            If Not .EOF Then
                MsgBox "La prenda " & vNvoMod & " YA existe en el cátalogo, NO es posible realizar la copia.", Box_Exclamacion, "Búsqueda de prendas"

                Exit Sub

            Else
                '*******************************************************************************
                
                ImagenOrigen = Cad_imagenes & Trim(T1(0).Text) & "-T.jpg"
                ImagenDestino = Cad_imagenes & Trim(vNvoMod) & "-T.jpg"
                
                If Not buscar_archivo(ImagenDestino) Then
                    FileCopy ImagenOrigen, ImagenDestino
                End If
                
                ImagenOrigen = Cad_imagenes & Trim(T1(0).Text) & "-F.jpg"
                ImagenDestino = Cad_imagenes & Trim(vNvoMod) & "-F.jpg"
                
                If Not buscar_archivo(ImagenDestino) Then
                    FileCopy ImagenOrigen, ImagenDestino
                End If
                
                '*******************************************************************************
                
                Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & VTipoPrendaId & "", mi_conexion, mi_recordset, Error, False)
    
                vFamTipoPrenda = IIf(mi_recordset.EOF, "", Trim(mi_recordset.Fields("Descripcion")))
                T1(0).Text = vNvoMod
                T1(1).Text = vFamTipoPrenda & " Modelo " & T1(0).Text
                
                '*******************************************************************************
                
                vEsnuevo = True
                guardar
                
            End If

        End With

    Else
        MsgBox "Es indispensable que digite el nuevo número de prenda a copiar.", Box_Informacion, "Copia de prendas"

        Exit Sub

    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Copiando Información"
    Err.Clear
End Sub

Private Sub ConfiguraGrid(pIndice As Integer, _
                          Optional pNuevo As Boolean = True, _
                          Optional pModificar As Boolean = True, _
                          Optional pEliminar As Boolean = True, _
                          Optional pSeleccionFilas As Boolean = True, _
                          Optional pTipoSeleccionFilas As Integer = 0)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim vTotalColumnsSplit0 As Integer

    Dim vTotalColumnasGrid  As Integer
    
    'Indica cuantas columnas serán utilizadas en el split 0
    
    Select Case pIndice

        Case 0 'Ficha - Lista de Materiales
            vTotalColumnsSplit0 = 1
            vTotalColumnasGrid = 9
        
        Case 1 'Ficha - Piezas de Patronaje
            vTotalColumnsSplit0 = 1
            vTotalColumnasGrid = 6
        
    End Select
    
    'Eliminar Columnas
    
    For xConta = (TDBGrid1(pIndice).Columns.count - 1) To 0 Step -1
        TDBGrid1(pIndice).Columns.Remove xConta
    Next
    
    'Agrega Columnas
    
    Dim vColumna As TrueOleDBGrid70.Column
    
    For xConta = 0 To (vTotalColumnasGrid - 1)
        Set vColumna = TDBGrid1(pIndice).Columns.Add(xConta)
    Next
    
    With TDBGrid1(pIndice) 'Configuración para todos los grids que se encuentren en este formulario
        .Visible = True
        .AllowAddNew = False
        .AllowArrows = True
        .AllowDelete = False
        .AllowUpdate = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = pSeleccionFilas 'True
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
        '.HeadLines = 2
        .InactiveBackColor = &HE0E0E0
        .InactiveForeColor = &H0&
        .InsertMode = True
        .MultiSelect = IIf(pTipoSeleccionFilas = 0, dbgMultiSelectNone, dbgMultiSelectSimple)
        .SelectedBackColor = &HDAC5AD
        .SelectedForeColor = &H0&
        .TabAcrossSplits = False
        .TabAction = dbgGridNavigation
        .TabStop = True
        .SelectedStyle.BackColor = &HC0FFFF
        .SelectedStyle.ForeColor = &H0&
        
        'configura la celda activa
        
        .MarqueeStyle = dbgHighlightCell
        .HighlightRowStyle.BackColor = &H80FF80 'Verde
        .HighlightRowStyle.ForeColor = &H0& 'Negro

        'Esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = True
        .EvenRowStyle.BackColor = &HE0D3C5
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'Configura la linea horizontal que aparece para el registro activo
        
        '.Splits(0).MarqueeStyle = dbgHighlightRow
        '.HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        '.HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        'activa un split dinamico
        
        .Splits(0).AllowSizing = True
        
        'Permite ampliar a 2 lineas por registro
        
        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        .RowHeight = 0 'Pone a una sola línea por registro
        
    End With
    
    '**********************************************************************************************************
    'Configura los splits que se utilizaran en el grid
    
    With TDBGrid1(pIndice)
        'Crea el objeto Split

        '        Dim s As TrueOleDBGrid70.Split
        '        Set s = .Splits.Add(0)
        '
        'Oculta todas las columnas
        
        Dim c    As TrueOleDBGrid70.Column

        Dim Cols As TrueOleDBGrid70.Columns

        Set Cols = .Splits(0).Columns

        For Each c In Cols

            c.Visible = False
        Next c

        'split 0
        For xConta = 0 To vTotalColumnsSplit0 - 1
            Cols(xConta).Visible = True
        Next

        'Configura el split 0, inmoviliza las columnas y no permite su redimension
        '        .Splits(0).SizeMode = dbgNumberOfColumns
        'split 0
        .Splits(0).Size = vTotalColumnsSplit0 + 1

        .Splits(0).AllowSizing = False
        '
        '        'Establece que columnas no serán visibles en el split secundario
        '
        '        Set Cols = .Splits(1).Columns
        '
        '        For xConta = 0 To vTotalColumnsSplit0 - 1
        '            Cols(xConta).Visible = False
        '        Next
        '
        'Configura el icono de seleccion de registros

        .Splits(0).RecordSelectors = True
        .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
        .Splits(0).RecordSelectorWidth = 300
        '.Splits(1).RecordSelectors = false

    End With

    '**********************************************************************************************************

    With TDBGrid1(pIndice)

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
            .Columns(xConta).Visible = False
        Next

    End With

    '------------------------------------------------------------------------------------------------------
    'columnas del Split 0
    
    TDBGrid1(pIndice).HeadLines = 2

    Select Case pIndice 'ClasificacionMaterial

        Case 0 'Ficha - Lista de Materiales

            With TDBGrid1(pIndice).Splits(0).Columns(0)
                .Caption = "Nùmero Material": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "NumMat": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 800: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 4
                '.BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(1)
                .Caption = "Clave A.M.P.": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "CodigoAlmacen": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 1500: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 15
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(2)
                .Caption = "Descripciòn del Material": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "DesMat": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 2500: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 50
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(3)
                .Caption = "Clasificacion": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "ClasificacionMaterial": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
                .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 50
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(4)
                .Caption = "Tamaño": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "Tamaño": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 1500: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 15
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(5)
                .Caption = "Modelo": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "Mod": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 1800: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 30
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(6)
                .Caption = "Descripciòn del Proceso": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "DesProc": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 1500: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 50
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(7)
                .Caption = "Cantidad": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "Cantidad": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 850: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 5
                '.BackColor = &H8000000F
            End With
        
            With TDBGrid1(pIndice).Splits(0).Columns(8)
                .Caption = "ID": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "ID": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
                .Width = 10: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 10
            End With

        Case 1 'Ficha - Piezas de Patronaje

            With TDBGrid1(pIndice).Splits(0).Columns(0)
                .Caption = "Nùmero Pieza": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "NumPza": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 800: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 4
                '.BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(1)
                .Caption = "Descripciòn de la pieza": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "DesPza": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 2500: .NumberFormat = "": .Visible = True: .Locked = True: .DataWidth = 50
                .BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(2)
                .Caption = "Cantidad Tela": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "CanTel": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 850: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 5
                '.BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(3)
                .Caption = "Cantidad Forro": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "CanFor": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 850: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 5
                '.BackColor = &H8000000F
            End With
            
            With TDBGrid1(pIndice).Splits(0).Columns(4)
                .Caption = "Cantidad Entretela": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "CanEnt": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
                .Width = 850: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 5
                '.BackColor = &H8000000F
            End With

            With TDBGrid1(pIndice).Splits(0).Columns(5)
                .Caption = "ID": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
                .DataField = "ID": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
                .Width = 10: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 10
            End With

    End Select
    
    '**********************************************************************************************************
    'Llena los combos que se utilizaran en el grid
    
    '    Call LlenaComboGrid(0) 'Tipo de ajustes
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "ConfiguraGrid"
    Err.Clear
End Sub

Private Sub RecordsetDesconectado(pIndiceGrid As Integer)

    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de Materiales
            Set mi_recordsetGrid0 = New ADODB.Recordset
    
            'Define los campos utilizado en el recordset desconectado
                    
            With mi_recordsetGrid0.Fields
                .Append "NumMat", adBSTR
                .Append "CodigoAlmacen", adBSTR
                .Append "Desmat", adBSTR
                .Append "Tamaño", adBSTR
                .Append "Mod", adBSTR
                .Append "DesProc", adBSTR
                .Append "Cantidad", adBSTR
                .Append "ClasificacionMaterial", adBSTR
                .Append "ID", adBSTR
            End With
                
            'Abre el recordset desconectado
                
            mi_recordsetGrid0.Open

        Case 1  'Ficha - Piezas de patronaje
            Set mi_recordsetGrid1 = New ADODB.Recordset

            'Define los campos utilizado en el recordset desconectado

            With mi_recordsetGrid1.Fields
                .Append "NumPza", adBSTR
                .Append "DesPza", adBSTR
                .Append "CanTel", adBSTR
                .Append "CanFor", adBSTR
                .Append "CanEnt", adBSTR
                .Append "ID", adBSTR
            End With

            'Abre el recordset desconectado

            mi_recordsetGrid1.Open
    End Select

End Sub

Private Sub NuevainformacionGrid(pIndiceGrid As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de materiales
            mi_recordsetGrid0.AddNew Array("NumMat", "CodigoAlmacen", "Desmat", "Tamaño", "Mod", "DesProc", "Cantidad", "ClasificacionMaterial"), Array("", "", "", "", "", "", "", "")
        
        Case 1  'Ficha - Piezas de Patronaje
            mi_recordsetGrid1.AddNew Array("NumPza", "DesPza", "CanTel", "CanFor", "CanEnt"), Array("", "", "", "", "")
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "NuevainformacionGrid"
    Err.Clear
End Sub

Private Sub MuestraInformacionGrid(pIndiceGrid As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim RecordsetOrigen As ADODB.Recordset
    
    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de materiales
            Error = False
            Call usersesion.Consulta("Execute BuscarPrendaMateriales '" & T1(0).Text & "'", mi_conexion, RecordsetOrigen, Error, False)

        Case 1  'Ficha - Piezas de Patronaje
            Error = False
            Call usersesion.Consulta("Execute BuscarPrendaPiezas '" & T1(0).Text & "'", mi_conexion, RecordsetOrigen, Error, False)
    End Select

    With RecordsetOrigen

        If Not .EOF Then

            Do While Not .EOF

                Select Case pIndiceGrid

                    Case 0  'Ficha - Lista de materiales
                        mi_recordsetGrid0.AddNew Array("NumMat", "CodigoAlmacen", "Desmat", "Tamaño", "Mod", "DesProc", "Cantidad", "ClasificacionMaterial", "ID"), Array(.Fields("NúmMat"), .Fields("CodigoAlmacen"), .Fields("Desmat"), .Fields("Tamaño"), .Fields("Mod"), .Fields("DesProc"), IIf(.Fields("CanMat") = 0, "", Format(.Fields("CanMat"), "#0.00")), .Fields("ClasificacionMaterial"), .Fields("HabilitacionId"))
                    
                    Case 1  'Ficha - Piezas de Patronaje
                        mi_recordsetGrid1.AddNew Array("NumPza", "DesPza", "CanTel", "CanFor", "CanEnt", "ID"), Array(.Fields("NumPza"), .Fields("DesPza"), IIf(.Fields("CanTel") = 0, "", Format(.Fields("CanTel"), "####0")), IIf(.Fields("CanFor") = 0, "", Format(.Fields("CanFor"), "####0")), IIf(.Fields("CanEnt") = 0, "", Format(.Fields("CanEnt"), "####0")), .Fields("TrazoId"))
                End Select

                .MoveNext
            Loop

        Else

            Select Case pIndiceGrid

                Case 0  'Ficha - Lista de materiales
                    NuevainformacionGrid 0

                Case 1  'Ficha - Piezas de Patronaje
                    NuevainformacionGrid 1
            End Select

        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "MuestraInformacionGrid"
    Err.Clear
End Sub

Private Function GuardarGrid(pIndiceGrid As Integer) As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vRegistro  As Integer

    Dim vBookmark0 As Variant

    Dim vBookmark1 As Variant
    
    '***************************************************************************************************
    '***************************************************************************************************
    'Eliminar fisicamente en la tabla los registros "eliminados" en el grid

    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de materiales

            If mi_recordsetGrid0.EOF Then
                vBookmark0 = 0
            Else
                vBookmark0 = mi_recordsetGrid0.Bookmark
            End If
            
            For xConta = LBound(aRegsEliminados0) + 1 To UBound(aRegsEliminados0)
                xQuery = "Execute EliminarRegsGridHabilitacion " & aRegsEliminados0(xConta) & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            Next

        Case 1  'Ficha - Piezas de patronaje

            If mi_recordsetGrid1.EOF Then
                vBookmark1 = 0
            Else
                vBookmark1 = mi_recordsetGrid1.Bookmark
            End If
            
            For xConta = LBound(aRegsEliminados1) + 1 To UBound(aRegsEliminados1)
                xQuery = "Execute EliminarRegsGridPzaPatronaje " & aRegsEliminados1(xConta) & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            Next

    End Select
    
    '***************************************************************************************************
    '***************************************************************************************************

    vRegistro = 0
    
    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de Materiales

            With mi_recordsetGrid0
                .MoveFirst
        
                Do While Not .EOF

                    If Len(Trim$(.Fields("NumMat"))) > 0 And Len(Trim$(.Fields("Cantidad"))) > 0 Then
                        If vEsnuevo = False And Len(.Fields("ID")) > 0 Then 'Edita el registro
                            xQuery = "Execute ActualizarGridHabilitacion "
                            xQuery = xQuery & "" & Trim(.Fields("ID")) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("NumMat"))) > 0, Trim(.Fields("NumMat")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ""
                            
                            Error = False
                            Set mi_comando = Nothing
                            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, vRegistro, Error)
                        Else 'Agrega el registro
                            xQuery = "Execute AgregarGridHabilitacion "
                            xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("NumMat"))) > 0, Trim(.Fields("NumMat")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ""
                            
                            Error = False
                            Set mi_comando = Nothing
                            Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, vRegistro, Error)
                        End If
                    End If
        
                    .MoveNext
                Loop

            End With

        Case 1  'Ficha - Piezas de Patronaje

            With mi_recordsetGrid1
                .MoveFirst
        
                Do While Not .EOF

                    If Len(Trim$(.Fields("NumPza"))) > 0 And Len(Trim$(.Fields("CanTel"))) > 0 Then
                        If vEsnuevo = False And Len(.Fields("ID")) > 0 Then 'Edita el registro
                            xQuery = "Execute ActualizarGridPzaPatronaje "
                            xQuery = xQuery & "" & Trim(.Fields("ID")) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("NumPza"))) > 0, Trim(.Fields("NumPza")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanTel"))) > 0, Trim(.Fields("CanTel")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanFor"))) > 0, Trim(.Fields("CanFor")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanEnt"))) > 0, Trim(.Fields("CanEnt")), 0) & ""
                            
                            Error = False
                            Set mi_comando = Nothing
                            Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, vRegistro, Error)
                        Else 'Agrega el registro
                            xQuery = "Execute AgregarGridGridPzaPatronaje "
                            xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("NumPza"))) > 0, Trim(.Fields("NumPza")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanTel"))) > 0, Trim(.Fields("CanTel")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanFor"))) > 0, Trim(.Fields("CanFor")), 0) & ","
                            xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CanEnt"))) > 0, Trim(.Fields("CanEnt")), 0) & ""
                            
                            Error = False
                            Set mi_comando = Nothing
                            Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, vRegistro, Error)
                        End If
                    End If
                    
                    .MoveNext
                Loop

            End With

    End Select

    Select Case pIndiceGrid

        Case 0  'Ficha - Lista de materiales
            mi_recordsetGrid0.Bookmark = vBookmark0

        Case 1  'Ficha - Piezas de patronaje
            mi_recordsetGrid1.Bookmark = vBookmark1
    End Select
    
    GuardarGrid = vRegistro

    '***************************************************************************************************
    '***************************************************************************************************

    Exit Function

EtiquetaError:

    If Err.Number = -2147217906 Then

        Select Case pIndiceGrid

            Case 0  'Ficha - Lista de materiales
                mi_recordsetGrid0.Bookmark = vBookmark0 - 1

            Case 1  'Ficha - Piezas de patronaje
                mi_recordsetGrid1.Bookmark = vBookmark1 - 1
        End Select

    ElseIf Err.Number = 3001 Then
    
    Else
        MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información Grid"
    End If
    
    Err.Clear
    GuardarGrid = vRegistro
End Function

Private Sub Text1_Change()

If Text1.Text = "" Then
Boton(3).Visible = True
End If
End Sub

Private Sub Text1_GotFocus()
If Text1.Locked = True Then
Text1.BackColor = vbRed
Else: Text1.BackColor = vbWhite

End If




End Sub
