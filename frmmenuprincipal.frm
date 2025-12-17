VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{3D800911-77E3-43DE-82EA-7FC87C713180}#1.1#0"; "cPopMenu6.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MENU 
   Appearance      =   0  'Flat
   BackColor       =   &H00400000&
   Caption         =   "Uniformes Altima S.A. de C.V"
   ClientHeight    =   8175
   ClientLeft      =   165
   ClientTop       =   435
   ClientWidth     =   11880
   DrawStyle       =   1  'Dash
   BeginProperty Font 
      Name            =   "Century Gothic"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmmenuprincipal.frx":0000
   LinkTopic       =   "Form2"
   Moveable        =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2985
      Left            =   3720
      TabIndex        =   27
      Top             =   4560
      Visible         =   0   'False
      Width           =   1935
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   2460
      Top             =   2820
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame FProceso 
      BackColor       =   &H00CE9611&
      Caption         =   "            ¡ Uniformes Altima !                "
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   1935
      Left            =   4920
      TabIndex        =   16
      Top             =   1800
      Visible         =   0   'False
      Width           =   3135
      Begin VB.PictureBox lblfondo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "frmmenuprincipal.frx":030A
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   19
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentDown 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   960
            TabIndex        =   20
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.PictureBox lblBarra 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "frmmenuprincipal.frx":209C
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   17
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentUp 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   960
            TabIndex        =   18
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
         Height          =   615
         Left            =   240
         OleObjectBlob   =   "frmmenuprincipal.frx":3E2E
         TabIndex        =   21
         Top             =   360
         Width           =   2655
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "frmmenuprincipal.frx":3E9A
         TabIndex        =   22
         Top             =   1080
         Width           =   2775
      End
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3480
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   480
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComDlg.CommonDialog CommonD 
      Left            =   1800
      Top             =   1920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   11280
      Top             =   360
   End
   Begin MSComCtl2.MonthView MV1 
      Height          =   2805
      Left            =   0
      TabIndex        =   2
      Top             =   3960
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   4948
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   180486145
      CurrentDate     =   39136
      MinDate         =   36526
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   3300
      OleObjectBlob   =   "frmmenuprincipal.frx":3F00
      Top             =   1980
   End
   Begin cPopMenu6.PopMenu ctlPopMenu 
      Left            =   2460
      Top             =   1920
      _ExtentX        =   1058
      _ExtentY        =   1058
      HighlightCheckedItems=   0   'False
      HighlightStyle  =   1
      OfficeXpStyle   =   -1  'True
      ActiveMenuForeColor=   0
      InActiveMenuForeColor=   0
      MenuBackgroundColor=   0
      BackgroundPicture=   "frmmenuprincipal.frx":4134
   End
   Begin MSComctlLib.ImageList ilsIcons 
      Left            =   1680
      Top             =   2580
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   14734277
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   14734277
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   50
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":8E0B
            Key             =   "ABRIR"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":923E
            Key             =   "CALCULADORA"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":9558
            Key             =   "CALENDARIO"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":9872
            Key             =   "GOOGLE"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":9BD0
            Key             =   "SALIR"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":9F22
            Key             =   "AGENTES"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":A274
            Key             =   "CLIENTES"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":A60E
            Key             =   "FORROS"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":A960
            Key             =   "MATERIALES"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":ACB2
            Key             =   "PRENDAS"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B004
            Key             =   "SASTRES"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B356
            Key             =   "PZASTRAZO"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B678
            Key             =   "TELAS"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B9CA
            Key             =   "MYT"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":15964
            Key             =   "PERSONAL"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":1F8FE
            Key             =   "CONCENTRADO"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":29898
            Key             =   "TOTALES"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":29BEA
            Key             =   "CIERRE"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":29F9C
            Key             =   "TALLAS"
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":2BE1E
            Key             =   "FACTURAS"
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":35DB8
            Key             =   "USUARIOS"
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":367CA
            Key             =   "NOTAS"
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":40764
            Key             =   "PARCIAL"
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":40A7E
            Key             =   "COPIAPED"
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":4AA18
            Key             =   "REPORTE"
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":549B2
            Key             =   "MUESTRAS"
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":54CCC
            Key             =   "RUTA"
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":5EC66
            Key             =   "EXPLOSION"
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":68C00
            Key             =   "HRS"
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":72B9A
            Key             =   "CARGA"
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":7CB34
            Key             =   "PROGRAMA"
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":86ACE
            Key             =   "COTIZA"
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":877A8
            Key             =   "RELOJ"
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":91742
            Key             =   "LIBERAR"
         EndProperty
         BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":9B6DC
            Key             =   "VENCIDOS"
         EndProperty
         BeginProperty ListImage36 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":A5676
            Key             =   "AVANCES"
         EndProperty
         BeginProperty ListImage37 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":AF610
            Key             =   "HOJA"
         EndProperty
         BeginProperty ListImage38 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B95AA
            Key             =   "CAMBIO"
         EndProperty
         BeginProperty ListImage39 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B98C4
            Key             =   "PT"
         EndProperty
         BeginProperty ListImage40 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B9BDE
            Key             =   "CONSUMO"
         EndProperty
         BeginProperty ListImage41 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":B9EF8
            Key             =   "PAGO"
         EndProperty
         BeginProperty ListImage42 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BE1CE
            Key             =   "Catalogo"
         EndProperty
         BeginProperty ListImage43 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BE568
            Key             =   "EMPRESA"
         EndProperty
         BeginProperty ListImage44 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BE902
            Key             =   "SAT"
         EndProperty
         BeginProperty ListImage45 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BEC9C
            Key             =   "COI"
         EndProperty
         BeginProperty ListImage46 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BF036
            Key             =   "XML"
         EndProperty
         BeginProperty ListImage47 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BF3D0
            Key             =   "SAE"
         EndProperty
         BeginProperty ListImage48 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BF76A
            Key             =   "PROSPECTO"
         EndProperty
         BeginProperty ListImage49 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BFB04
            Key             =   "PROSPECTOCERRAR"
         EndProperty
         BeginProperty ListImage50 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmenuprincipal.frx":BFE9E
            Key             =   "FALLASENTREGA"
         EndProperty
      EndProperty
   End
   Begin VB.Label Label22 
      Caption         =   "Label22"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   3000
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label21 
      Caption         =   "Label21"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   30
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label19 
      Caption         =   "Label19"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   28
      Top             =   2520
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label18 
      Caption         =   "Label18"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   26
      Top             =   2280
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label17 
      Caption         =   "Label17"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   25
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label16 
      Caption         =   "Label16"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   24
      Top             =   1800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   23
      Top             =   1560
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   15
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   14
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   13
      Top             =   840
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   12
      Top             =   600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label10 
      Caption         =   "Label10"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2520
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   2280
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label6 
      Caption         =   "Label6"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   3480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Image Image1 
      Height          =   8115
      Left            =   0
      Picture         =   "frmmenuprincipal.frx":C0238
      Stretch         =   -1  'True
      Top             =   0
      Width           =   11970
   End
   Begin VB.Menu MnuVentasTop 
      Caption         =   "Ventas"
      Begin VB.Menu MnuCatVentasTop 
         Caption         =   "Catálogos"
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Agentes"
            Index           =   0
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Sastres"
            Index           =   1
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Clientes Marketing"
            Index           =   2
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Clientes p/ cotizar"
            Index           =   3
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Familias de Géneros"
            Index           =   4
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Familias de Prendas"
            Index           =   5
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Familias de Composiciones"
            Index           =   6
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Precios"
            Index           =   7
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Gerentes"
            Index           =   8
         End
         Begin VB.Menu MnuCatVentas 
            Caption         =   "Estatus Seguimiento"
            Index           =   9
         End
      End
      Begin VB.Menu MnuCotizaTop 
         Caption         =   "Cotizaciones"
      End
      Begin VB.Menu MnuPropuestaTop 
         Caption         =   "Propuesta de Uniformes"
      End
      Begin VB.Menu MnuExpedientesTop 
         Caption         =   "Expedientes"
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Captura de Pedido"
            Index           =   0
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Lista de Personal"
            Index           =   1
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Concentrado Normal"
            Index           =   2
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Concentrado Especial"
            Index           =   3
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Totales X R. Social"
            Index           =   4
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Abrir/Cerrar Expediente"
            Index           =   5
         End
         Begin VB.Menu MnuExpedientes 
            Caption         =   "Copia de Pedido"
            Index           =   6
         End
      End
      Begin VB.Menu MnuProspectosVenta 
         Caption         =   "Prospectos de Venta"
      End
      Begin VB.Menu MnuCierreProspectosVenta 
         Caption         =   "Cierre de Prospectos de Venta"
      End
      Begin VB.Menu MnuPresentaciones 
         Caption         =   "Presentaciones"
      End
      Begin VB.Menu MnuSolicitudSastres 
         Caption         =   "Solicitud de Sastre(s)"
      End
      Begin VB.Menu MnuG1Top 
         Caption         =   "-"
      End
      Begin VB.Menu MnuVentasReportesTop 
         Caption         =   "Reportes"
         Begin VB.Menu MnuVentasReportesCatTop 
            Caption         =   "Catálogos"
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Agentes"
               Index           =   0
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Sastres"
               Index           =   1
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Clientes"
               Index           =   2
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Fecha de Alta y Modif. de Clientes"
               Index           =   3
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Familias de Géneros"
               Index           =   4
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Familias de Prendas"
               Index           =   5
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Familias de Composiciones"
               Index           =   6
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Precios de Venta"
               Index           =   7
            End
            Begin VB.Menu MnuVentasReportesCat 
               Caption         =   "Clientes Por Agente"
               Index           =   8
            End
         End
         Begin VB.Menu MnuVentasRCotizaTop 
            Caption         =   "Cotizaciones"
            Begin VB.Menu CotizaPMTop 
               Caption         =   "Papel Membretado"
               Begin VB.Menu CotizaPM 
                  Caption         =   "General"
                  Index           =   0
               End
               Begin VB.Menu CotizaPM 
                  Caption         =   "General c/ Curriculum"
                  Index           =   1
               End
               Begin VB.Menu CotizaPMDTop 
                  Caption         =   "Desglosadas"
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 3 Coordinados"
                     Index           =   0
                  End
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 4 Coordinados"
                     Index           =   1
                  End
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 5 Coordinados"
                     Index           =   2
                  End
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 3 Coordinados c/ Curriculum"
                     Index           =   3
                  End
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 4 Coordinados c/ Curriculum"
                     Index           =   4
                  End
                  Begin VB.Menu CotizaPMD 
                     Caption         =   "Con 5 Coordinados c/ Curriculum"
                     Index           =   5
                  End
               End
            End
            Begin VB.Menu CotizaMailTOP 
               Caption         =   "Vía Mail"
               Begin VB.Menu CotizaMail 
                  Caption         =   "General"
                  Index           =   0
               End
               Begin VB.Menu CotizaMail 
                  Caption         =   "General c/ Curriculum"
                  Index           =   1
               End
               Begin VB.Menu CotizaMailDTop 
                  Caption         =   "Desglosadas"
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 3 Coordinados"
                     Index           =   0
                  End
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 4 Coordinados"
                     Index           =   1
                  End
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 5 Coordinados"
                     Index           =   2
                  End
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 3 Coordinados c/ Curriculum"
                     Index           =   3
                  End
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 4 Coordinados c/ Curriculum"
                     Index           =   4
                  End
                  Begin VB.Menu CotizaMailD 
                     Caption         =   "Con 5 Coordinados c/ Curriculum"
                     Index           =   5
                  End
               End
            End
         End
         Begin VB.Menu MnuVentasRETop 
            Caption         =   "Expedientes"
            Begin VB.Menu MnuVentasRE 
               Caption         =   "Pedido X Cliente"
               Index           =   0
            End
            Begin VB.Menu MnuVentasCar 
               Caption         =   "Carta de Composturas Dama"
            End
            Begin VB.Menu MnuVentasCarC 
               Caption         =   "Carta de Compostruas Caballero"
            End
            Begin VB.Menu REPRSTop 
               Caption         =   "Pedido X R. Social"
               Begin VB.Menu REPRS 
                  Caption         =   "General"
                  Index           =   0
               End
               Begin VB.Menu REPRS 
                  Caption         =   "Normal y Especial"
                  Index           =   1
               End
               Begin VB.Menu REPRS 
                  Caption         =   "General Digital"
                  Index           =   2
               End
            End
            Begin VB.Menu REPxSTop 
               Caption         =   "Pedido X Sucursal"
               Begin VB.Menu REPxS 
                  Caption         =   "General"
                  Index           =   0
               End
               Begin VB.Menu REPxS 
                  Caption         =   "Normal"
                  Index           =   1
               End
               Begin VB.Menu REPxS 
                  Caption         =   "Especial"
                  Index           =   2
               End
            End
            Begin VB.Menu REConTop 
               Caption         =   "Concentrados"
               Begin VB.Menu REConGTop 
                  Caption         =   "General"
                  Begin VB.Menu REConG 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConG 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConG 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConGRSTop 
                  Caption         =   "General X R. Social"
                  Begin VB.Menu REConGRS 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConGRS 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConGRS 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConGSTop 
                  Caption         =   "General X Sucursal"
                  Begin VB.Menu REConGS 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConGS 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConGS 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConNTop 
                  Caption         =   "Normal"
                  Begin VB.Menu REConN 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConN 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConN 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConNRSTop 
                  Caption         =   "Normal X R. Social"
                  Begin VB.Menu REConNRS 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConNRS 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConNRS 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConNSTop 
                  Caption         =   "Normal X Sucursal"
                  Begin VB.Menu REConNS 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConNS 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConNS 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConETop 
                  Caption         =   "Especial"
                  Begin VB.Menu REConE 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConE 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConE 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConEXMTop 
                  Caption         =   "Especial X Montos"
                  Begin VB.Menu REConEXM 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConEXM 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConEXM 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConERSTop 
                  Caption         =   "Especial X R. Social"
                  Begin VB.Menu REConERS 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConERS 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConERS 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConERSMTop 
                  Caption         =   "Especial X Montos X R. Social"
                  Begin VB.Menu REConERSM 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConERSM 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConERSM 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConESTop 
                  Caption         =   "Especial X Sucursal"
                  Begin VB.Menu REConES 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConES 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConES 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
               Begin VB.Menu REConESMTop 
                  Caption         =   "Especial X Montos X Sucursal"
                  Begin VB.Menu REConESM 
                     Caption         =   "Hasta 30 Modelos"
                     Index           =   0
                  End
                  Begin VB.Menu REConESM 
                     Caption         =   "Hasta 42 Modelos"
                     Index           =   1
                  End
                  Begin VB.Menu REConESM 
                     Caption         =   "Hasta 70 Modelos"
                     Index           =   2
                  End
               End
            End
            Begin VB.Menu MnuVentasATop 
               Caption         =   "Ayuda Visual"
            End
         End
         Begin VB.Menu MnuVentasGTop 
            Caption         =   "Gerencia"
            Begin VB.Menu MnuVentasG 
               Caption         =   "Resumen de Ventas por Prendas"
               Index           =   0
            End
         End
      End
   End
   Begin VB.Menu MnuContaTOP 
      Caption         =   "Contabilidad"
      Begin VB.Menu MnuContaCatTop 
         Caption         =   "Catálogos"
         Begin VB.Menu MnuContaCat 
            Caption         =   "Clientes"
            Index           =   0
         End
         Begin VB.Menu MnuContaCat 
            Caption         =   "Impuestos"
            Index           =   1
         End
         Begin VB.Menu MnuContaCat 
            Caption         =   "Unidades de Medida"
            Index           =   2
         End
         Begin VB.Menu MnuContaCat 
            Caption         =   "Formas de Pago"
            Index           =   3
         End
      End
      Begin VB.Menu MnuContaCFDTop 
         Caption         =   "Configuración Comprobantes Fiscales Digitales"
         Begin VB.Menu MnuContaCFD 
            Caption         =   "Tipos de Documento"
            Index           =   0
         End
         Begin VB.Menu MnuContaCFD 
            Caption         =   "Datos de la Empresa"
            Index           =   1
         End
         Begin VB.Menu MnuContaCFD 
            Caption         =   "Cuentas Contables Aspel COI"
            Index           =   2
         End
      End
      Begin VB.Menu MnuConta 
         Caption         =   "-"
         Index           =   0
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Facturas"
         Index           =   1
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Parcialidades"
         Enabled         =   0   'False
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Pagos"
         Index           =   3
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Notas de Crédito"
         Index           =   4
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Observaciones de pedidos"
         Index           =   5
      End
      Begin VB.Menu MnuConta 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Reporte Mensual SAT"
         Index           =   7
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Polizas Modelo Aspel COI"
         Index           =   8
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Visor de CFDs (.XML)"
         Index           =   9
      End
      Begin VB.Menu MnuConta 
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Abrir Impresión"
         Enabled         =   0   'False
         Index           =   11
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Eliminar factura en borrador"
         Enabled         =   0   'False
         Index           =   12
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Eliminar parcialidades en borrador"
         Enabled         =   0   'False
         Index           =   13
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Eliminar Pagos en borrador"
         Enabled         =   0   'False
         Index           =   14
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Eliminar Notas de Credito en borrador"
         Enabled         =   0   'False
         Index           =   15
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "-"
         Index           =   16
         Visible         =   0   'False
      End
      Begin VB.Menu MnuConta 
         Caption         =   "Respaldo de CFDIs de proveedores"
         Index           =   17
      End
      Begin VB.Menu MnuConta 
         Caption         =   "-"
         Index           =   18
      End
      Begin VB.Menu MnuRepContaTOP 
         Caption         =   "Reportes"
         Begin VB.Menu MnuRepConta 
            Caption         =   "Facturas"
            Index           =   0
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Facturas 2"
            Index           =   1
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Parcialidades"
            Enabled         =   0   'False
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Notas de Crédito"
            Index           =   3
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Notas de Crédito 2"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Fac, Parc y Notas X Cliente"
            Index           =   5
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Fac, Parc y Notas X Pedido"
            Index           =   6
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Facturas x Fecha"
            Index           =   7
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Parcialidades x Fecha"
            Index           =   8
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Facturas Desglosadas"
            Index           =   9
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Resumen de Prendas Facturadas"
            Index           =   10
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Resumen de Prendas Especiales"
            Index           =   11
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Control de Expedientes"
            Index           =   12
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Cartera de Cobranza"
            Index           =   13
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Pedidos Vs. Facturación"
            Index           =   14
         End
         Begin VB.Menu MnuRepConta 
            Caption         =   "Pagos Recibidos"
            Index           =   15
         End
      End
   End
   Begin VB.Menu MnuDiTOP 
      Caption         =   "Diseño"
      Begin VB.Menu MnuDiCatTop 
         Caption         =   "Catalogos"
         Begin VB.Menu MnuDiCat 
            Caption         =   "Marcas"
            Index           =   0
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Colores"
            Index           =   1
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Materiales"
            Index           =   2
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "PzasTrazo"
            Index           =   3
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Consulta de Forros"
            Index           =   4
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Consulta de Telas"
            Index           =   5
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Familias de Géneros"
            Index           =   6
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Familias de Prendas"
            Index           =   7
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Cambio modelo botón"
            Index           =   8
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Mantenimiento de Prendas"
            Index           =   9
         End
         Begin VB.Menu MnuDiCat 
            Caption         =   "Desactivar / Activar de Prendas"
            Index           =   10
         End
      End
      Begin VB.Menu MnuRepDiTOP 
         Caption         =   "Reportes"
         Begin VB.Menu RepCargaDi 
            Caption         =   "Carga de Producción Mensual"
            Index           =   0
         End
         Begin VB.Menu RepCargaDi 
            Caption         =   "Muestras Pendientes por Entregar"
            Index           =   1
         End
         Begin VB.Menu MnuRepDiCatTOP 
            Caption         =   "Catalogos"
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Marcas"
               Enabled         =   0   'False
               Index           =   0
               Visible         =   0   'False
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Colores"
               Enabled         =   0   'False
               Index           =   1
               Visible         =   0   'False
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Materiales"
               Index           =   2
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "PzasTrazo"
               Index           =   3
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Forros"
               Index           =   4
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Telas"
               Index           =   5
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Familias de Géneros"
               Index           =   6
            End
            Begin VB.Menu MnuRepDiCat 
               Caption         =   "Familias de Prendas"
               Index           =   7
            End
            Begin VB.Menu MnuRepDiPreeTOP 
               Caption         =   "Prendas"
               Begin VB.Menu MnuRepDiPreCat 
                  Caption         =   "Catalogo"
                  Index           =   0
               End
               Begin VB.Menu MnuRepDiPreCat 
                  Caption         =   "Consumos"
                  Index           =   1
               End
               Begin VB.Menu MnuRepDiPreCat 
                  Caption         =   "Dibujos Medianos"
                  Index           =   2
               End
               Begin VB.Menu MnuRepDiPreCat 
                  Caption         =   "Dibujos Grandes"
                  Index           =   3
               End
               Begin VB.Menu MnuRepDiPreCat 
                  Caption         =   "Ficha técnica General"
                  Index           =   4
               End
            End
         End
      End
      Begin VB.Menu AvacesDiseno 
         Caption         =   "Avances"
         Index           =   0
      End
   End
   Begin VB.Menu MnuProdTOP 
      Caption         =   "Producción"
      Begin VB.Menu MnuTempTop 
         Caption         =   "Catalogos"
         Begin VB.Menu MnuCat 
            Caption         =   "Colores"
            Index           =   0
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Consulta de Forros"
            Index           =   1
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Materiales"
            Index           =   2
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Cambio modelo botón"
            Index           =   3
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Consulta de Prendas"
            Index           =   4
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Piezas de Trazo"
            Index           =   5
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Consulta de Telas"
            Index           =   6
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Procesos"
            Index           =   7
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Rutas"
            Index           =   8
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Porc. Corte"
            Index           =   9
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Instrucciones de Cuidado"
            Index           =   10
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Fallas de Entrega"
            Index           =   11
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Mantenimiento de Forros"
            Index           =   12
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Mantenimiento de Prendas"
            Index           =   13
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Mantenimiento de Telas"
            Index           =   14
         End
         Begin VB.Menu MnuCat 
            Caption         =   "Activar/Desactivar Prendas"
            Index           =   15
         End
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Generar Calendario"
         Index           =   0
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Pedido Muestras/Reposiciones"
         Index           =   1
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Abrir/Cerrar Expediente"
         Index           =   2
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Cambio de fechas de Expedientes"
         Index           =   3
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Tallas del Personal"
         Index           =   4
      End
      Begin VB.Menu MnuProd 
         Caption         =   "O.P. de Muestras"
         Index           =   5
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Control de Pedidos"
         Index           =   6
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Asignar Ruta Estándar/Programa"
         Index           =   7
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Explosión de Procesos"
         Index           =   8
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Cancelar explosión del pedido"
         Index           =   9
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Calcúlo de Carga de Producción"
         Index           =   10
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Calendario de Hrs. Hábiles"
         Index           =   11
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Programa de Producción x Día"
         Index           =   12
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Generar Programa Trazo/Fus y Foleo"
         Index           =   13
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Consulta de OP de Telas Faltantes"
         Index           =   14
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Selección de Prendas para Maquila"
         Index           =   15
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Avances de Producción"
         Index           =   16
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Prendas X Recibir X Maquilero"
         Index           =   17
         Begin VB.Menu PrenMaq 
            Caption         =   "Fecha Planeada"
            Index           =   0
         End
         Begin VB.Menu PrenMaq 
            Caption         =   "Fecha de Entrega"
            Index           =   1
         End
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Generar Programa de Prod. Term."
         Index           =   18
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Pedidos X Vencer"
         Index           =   19
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Control de Piso"
         Index           =   20
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Liberación de Pedidos"
         Index           =   21
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Hoja de Tonos"
         Index           =   22
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Etiquetas de Composición"
         Index           =   23
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Prendas Faltantes Por Entregar Por Pedido"
         Index           =   24
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Pedidos Entregados Totalmente"
         Index           =   25
      End
      Begin VB.Menu MnuProd 
         Caption         =   "Cancelar Entrega Total de Pedido"
         Index           =   26
      End
      Begin VB.Menu MnuProd 
         Caption         =   "-"
         Index           =   27
      End
      Begin VB.Menu MnuRepPTOP 
         Caption         =   "Reportes"
         Begin VB.Menu MnuCatRTop 
            Caption         =   "Catalogos"
            Begin VB.Menu MnuCatR 
               Caption         =   "Forros"
               Index           =   0
            End
            Begin VB.Menu MnuCatR 
               Caption         =   "Materiales"
               Index           =   1
            End
            Begin VB.Menu MnuCatR 
               Caption         =   "Pzas de Trazo"
               Index           =   2
            End
            Begin VB.Menu MnuCatR 
               Caption         =   "Telas"
               Index           =   3
            End
            Begin VB.Menu MnuCatR 
               Caption         =   "Procesos"
               Index           =   4
            End
            Begin VB.Menu MnuCatR 
               Caption         =   "Rutas"
               Index           =   5
            End
            Begin VB.Menu MnuCatRPRTOP 
               Caption         =   "Prendas"
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Catálogo"
                  Index           =   0
               End
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Vigentes"
                  Enabled         =   0   'False
                  Index           =   1
                  Visible         =   0   'False
               End
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Descontinuadas"
                  Enabled         =   0   'False
                  Index           =   2
                  Visible         =   0   'False
               End
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Consumos"
                  Index           =   3
               End
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Dibujos Medianos"
                  Index           =   4
               End
               Begin VB.Menu MnuCatRPR 
                  Caption         =   "Dibujos Grandes"
                  Index           =   5
               End
            End
            Begin VB.Menu MnuCatRFTTOP 
               Caption         =   "Fichas Técnicas"
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "General"
                  Index           =   0
               End
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "Almacén M.P."
                  Index           =   1
               End
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "Almacén P.T."
                  Index           =   2
               End
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "Compras"
                  Index           =   3
               End
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "Corte"
                  Index           =   4
               End
               Begin VB.Menu MnuCatRFT 
                  Caption         =   "Maquila"
                  Index           =   5
               End
            End
         End
         Begin VB.Menu MnuRepPExpTOP 
            Caption         =   "Expedientes Recibidos"
            Begin VB.Menu MnuRepPExp 
               Caption         =   "Por Día"
               Index           =   0
            End
            Begin VB.Menu MnuRepPExp 
               Caption         =   "Por Mes"
               Index           =   1
            End
         End
         Begin VB.Menu MnuRepP 
            Caption         =   "Identificación del Pedido"
            Index           =   0
         End
         Begin VB.Menu MnuRepP 
            Caption         =   "Tallas del Personal"
            Index           =   1
         End
         Begin VB.Menu MnuRepPOPTOP 
            Caption         =   "Ordenes de Producción"
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Almacén"
               Index           =   0
            End
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Almacen X Consec"
               Index           =   1
            End
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Altíma"
               Index           =   2
            End
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Altíma X Consec"
               Index           =   3
            End
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Maquila"
               Index           =   4
            End
            Begin VB.Menu MnuRepPOP 
               Caption         =   "Maquila X Consec"
               Index           =   5
            End
         End
         Begin VB.Menu MnuRepPAyudaTOP 
            Caption         =   "Ayuda Visual"
         End
         Begin VB.Menu MnuRepPEtiquetasTOP 
            Caption         =   "Etiquetas"
            Begin VB.Menu MnuRepPEtiquetas 
               Caption         =   "Normales"
               Index           =   0
            End
            Begin VB.Menu MnuRepPEtiquetas 
               Caption         =   "Especiales"
               Index           =   1
            End
            Begin VB.Menu MnuRepPEtiquetas 
               Caption         =   "Personalizadas"
               Index           =   2
            End
         End
         Begin VB.Menu MnuRepPBultosTOP 
            Caption         =   "Control de Bultos"
            Begin VB.Menu MnuRepPBultos 
               Caption         =   "Formato X Pedido"
               Index           =   0
            End
            Begin VB.Menu MnuRepPBultos 
               Caption         =   "Formato en Blanco"
               Index           =   1
            End
         End
         Begin VB.Menu MnuRepPMuestrasTOP 
            Caption         =   "Muestras por modelo"
            Begin VB.Menu MnuRepPMuestras 
               Caption         =   "Orden Altima"
               Index           =   0
            End
            Begin VB.Menu MnuRepPMuestras 
               Caption         =   "Orden Almacén"
               Index           =   1
            End
            Begin VB.Menu MnuRepPMuestras 
               Caption         =   "Orden Maquila"
               Index           =   2
            End
            Begin VB.Menu MnuRepPMuestras 
               Caption         =   "Resumen X Modelo"
               Index           =   3
            End
            Begin VB.Menu MnuRepPMuestras 
               Caption         =   "Resumen X Tela"
               Index           =   4
            End
         End
         Begin VB.Menu MnuRepPProgramaTOP 
            Caption         =   "Programas"
            Begin VB.Menu MnuRepPPrograma 
               Caption         =   "Trazo X Programa"
               Index           =   0
            End
            Begin VB.Menu MnuRepPPrograma 
               Caption         =   "Trazo X Fechas Plan"
               Index           =   1
            End
            Begin VB.Menu MnuRepPPrograma 
               Caption         =   "Corte"
               Index           =   2
            End
            Begin VB.Menu MnuRepPPrograma 
               Caption         =   "Foleo y Fusión"
               Index           =   3
            End
            Begin VB.Menu MnuRepPPrograma 
               Caption         =   "Almacen"
               Index           =   4
            End
         End
         Begin VB.Menu MnuSalidasMaqTOP 
            Caption         =   "Salidas a Maquila"
         End
         Begin VB.Menu MnuEntradasMaqTOP 
            Caption         =   "Entradas de Maquila"
            Begin VB.Menu MnuEntradasMaq 
               Caption         =   "Confección"
               Index           =   0
            End
            Begin VB.Menu MnuEntradasMaq 
               Caption         =   "Prod. Term."
               Index           =   1
            End
         End
         Begin VB.Menu MnuRepPLiberadosTOP 
            Caption         =   "Pedidos Liberados"
         End
         Begin VB.Menu ResumenCTOP 
            Caption         =   "Resumen de prendas cortadas"
         End
         Begin VB.Menu ResumenFTOP 
            Caption         =   "Resumen Producción x Prenda"
         End
         Begin VB.Menu ResumenPTOP 
            Caption         =   "Resumen Pedidos Ent. x Prenda"
         End
         Begin VB.Menu MnuProdRep 
            Caption         =   "Muestras Faltantes Por Entregar por Pedido"
            Index           =   0
         End
         Begin VB.Menu MnuProdRep 
            Caption         =   "Prendas Faltantes Por Entregar por Pedido"
            Index           =   1
         End
         Begin VB.Menu MnuProdRep 
            Caption         =   "Pedidos Listos Para Su Entrega"
            Index           =   2
         End
         Begin VB.Menu MnuProdRep 
            Caption         =   "Pedidos Entregados total y/o parcialmente"
            Index           =   3
         End
         Begin VB.Menu MnuProdRep 
            Caption         =   "Carga de Producción Mensual"
            Index           =   4
         End
      End
   End
   Begin VB.Menu MnuAplicaTop 
      Caption         =   "Aplicaciones"
      Begin VB.Menu MnuAplica 
         Caption         =   "Abrir programa externo"
         Index           =   0
      End
      Begin VB.Menu MnuAplica 
         Caption         =   "Calculadora"
         Index           =   1
      End
      Begin VB.Menu MnuAplica 
         Caption         =   "Calendario"
         Index           =   2
      End
      Begin VB.Menu MnuAplica 
         Caption         =   "Abrir Google"
         Index           =   3
      End
      Begin VB.Menu MnuAplica 
         Caption         =   "Exportar Informe a PDF"
         Index           =   4
      End
      Begin VB.Menu MnuAplica 
         Caption         =   "Consumo X Tela"
         Index           =   5
      End
   End
   Begin VB.Menu MnuAdminTop 
      Caption         =   "Administración"
      Begin VB.Menu MnuAdmin 
         Caption         =   "Usuarios"
         Index           =   0
      End
      Begin VB.Menu MnuAdmin 
         Caption         =   "Cambiar No Pedido"
         Index           =   1
      End
      Begin VB.Menu MnuAdmin 
         Caption         =   "Cambio de Agente X Cliente"
         Index           =   2
      End
   End
   Begin VB.Menu mnuAlmacenMPTop 
      Caption         =   "Almacén M.P."
      Begin VB.Menu mnuExistTop 
         Caption         =   "Exportar/Importar Existencias"
         Index           =   0
      End
      Begin VB.Menu MnuCatMPTop 
         Caption         =   "Catálogos"
         Begin VB.Menu MnuCatMP 
            Caption         =   "Almacenes"
            Index           =   0
         End
         Begin VB.Menu MnuCatMP 
            Caption         =   "Familia de Artículos"
            Index           =   1
         End
         Begin VB.Menu MnuCatMP 
            Caption         =   "Importación Información de SAE"
            Index           =   2
         End
         Begin VB.Menu MnuCatMP 
            Caption         =   "Artículos"
            Index           =   3
         End
         Begin VB.Menu MnuCatMP 
            Caption         =   "Mapeo de Almacenes"
            Index           =   4
         End
         Begin VB.Menu MnuCatMP 
            Caption         =   "Materiales"
            Index           =   5
         End
      End
      Begin VB.Menu mnuAlmacenMP 
         Caption         =   "Surtir Pedidos"
         Index           =   0
      End
      Begin VB.Menu MnuHabilitacionTop 
         Caption         =   "Habilitación"
         Begin VB.Menu MnuHabilitacion 
            Caption         =   "Generar Etiquetas Muestrario"
            Index           =   0
         End
         Begin VB.Menu MnuHabilitacion 
            Caption         =   "Eliminar Etiquetas Muestrario"
            Index           =   1
         End
      End
      Begin VB.Menu MnuAlmacenInvFisTop 
         Caption         =   "Inventario Físico"
         Begin VB.Menu MnuAlmacenInvFis 
            Caption         =   "Captura de PreInventario"
            Index           =   0
         End
         Begin VB.Menu MnuAlmacenInvFis 
            Caption         =   "Captura de Inventario Físico"
            Index           =   1
         End
         Begin VB.Menu MnuAlmacenInvFis 
            Caption         =   "Captura de Conteos X Diferencia"
            Index           =   2
         End
      End
      Begin VB.Menu MnuSep1Top 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAlmacenMPReportesTop 
         Caption         =   "Reportes"
         Begin VB.Menu MnuAlmacenMPReportesCatTop 
            Caption         =   "Catálogos"
            Begin VB.Menu MnuAlmacenMPReportesCat 
               Caption         =   "Almacenes"
               Index           =   0
            End
            Begin VB.Menu MnuAlmacenMPReportesCat 
               Caption         =   "Familia de Artículos"
               Index           =   1
            End
            Begin VB.Menu MnuAlmacenMPReportesCat 
               Caption         =   "Artículos"
               Index           =   2
            End
            Begin VB.Menu MnuAlmacenMPReportesCat 
               Caption         =   "Mapeo de Almacenes"
               Index           =   3
            End
         End
         Begin VB.Menu MnuAlmacenMPReportesIFTop 
            Caption         =   "Inventario Físico"
            Begin VB.Menu MnuAlmacenMPReportesIF 
               Caption         =   "PreInventario"
               Index           =   0
            End
            Begin VB.Menu MnuAlmacenMPMarbetesTop 
               Caption         =   "Marbetes"
               Begin VB.Menu MnuAlmacenMPMarbetes 
                  Caption         =   "Claves sin marbetear"
                  Index           =   0
               End
               Begin VB.Menu MnuAlmacenMPMarbetes 
                  Caption         =   "Marbetes por rango de clave"
                  Index           =   1
               End
               Begin VB.Menu MnuAlmacenMPMarbetes 
                  Caption         =   "Marbetes por rango de folio"
                  Index           =   2
               End
               Begin VB.Menu MnuAlmacenMPMarbetes 
                  Caption         =   "Marbetes NO emitidos"
                  Index           =   3
               End
            End
            Begin VB.Menu MnuAlmacenMPReportesIF1 
               Caption         =   "Control diferencias de conteos"
               Index           =   0
            End
            Begin VB.Menu MnuAlmacenMPReportesIF1 
               Caption         =   "Marbetes diferencias de conteos"
               Index           =   1
            End
            Begin VB.Menu MnuAlmacenMPReportesIF1 
               Caption         =   "Existencias negativas inv. físico en almacén 1"
               Index           =   2
            End
            Begin VB.Menu MnuAlmacenMPReportesIF1 
               Caption         =   "Diferencias físico vs. teórico"
               Index           =   3
            End
            Begin VB.Menu MnuAlmacenMPReportesIF1 
               Caption         =   "Diferencias de inventario físico Vs. teórico"
               Index           =   4
            End
         End
      End
   End
   Begin VB.Menu MnuServicioClienteTop 
      Caption         =   "Servicio al Cliente"
      Begin VB.Menu MnuCatServicioClienteTop 
         Caption         =   "Catálogos"
         Begin VB.Menu MnuCatServicioCliente 
            Caption         =   "Tipos de Ajuste"
            Index           =   0
         End
         Begin VB.Menu MnuCatServicioCliente 
            Caption         =   "Actividades"
            Index           =   1
         End
         Begin VB.Menu MnuCatServicioCliente 
            Caption         =   "Personal de Costura"
            Index           =   2
         End
         Begin VB.Menu MnuCatServicioCliente 
            Caption         =   "Materiales Sastres"
            Index           =   3
         End
         Begin VB.Menu MnuCatServicioCliente 
            Caption         =   "Correo Electrónico para Notificaciones"
            Index           =   4
         End
      End
      Begin VB.Menu MnuServicioCliente 
         Caption         =   "Asignación-Solicitud de Sastre(s)"
         Index           =   0
      End
      Begin VB.Menu MnuServicioCliente 
         Caption         =   "Toma de Ajustes Por Pedido"
         Index           =   1
      End
      Begin VB.Menu MnuServicioCliente 
         Caption         =   "Avances de Ajustes"
         Index           =   2
      End
      Begin VB.Menu MnuRepServicioClienteTop 
         Caption         =   "Reportes"
         Begin VB.Menu MnuRepServicioCliente 
            Caption         =   "Actividades Asignadas Por Sastre"
            Index           =   0
         End
         Begin VB.Menu MnuRepServicioCliente 
            Caption         =   "Actividades Realizadas Por Sastre"
            Index           =   1
         End
         Begin VB.Menu MnuRepServicioCliente 
            Caption         =   "Avances de Prendas"
            Index           =   2
         End
         Begin VB.Menu MnuRepServicioCliente 
            Caption         =   "Avances De Marcado por Sastre"
            Index           =   3
         End
         Begin VB.Menu MnuRepServicioCliente 
            Caption         =   "Avances de Costura Por Operario"
            Index           =   4
         End
      End
   End
   Begin VB.Menu MnuMuestrarioTop 
      Caption         =   "Muestrario"
      Begin VB.Menu MnuExpMueTop 
         Caption         =   "Expedientes"
         Begin VB.Menu MnuExpedientesMuestrario 
            Caption         =   "Captura de Pedido"
            Index           =   0
         End
         Begin VB.Menu MnuExpedientesMuestrario 
            Caption         =   "Lista de Personal"
            Index           =   1
         End
         Begin VB.Menu MnuExpedientesMuestrario 
            Caption         =   "Concetrado Especial"
            Index           =   2
         End
         Begin VB.Menu MnuExpedientesMuestrario 
            Caption         =   "Totales X Razón Social"
            Index           =   3
         End
      End
      Begin VB.Menu MnuMuestrario0 
         Caption         =   "Abrir / Cerrar Expediente"
         Index           =   0
      End
      Begin VB.Menu MnuMuestrario1 
         Caption         =   "Captura de Tallas"
         Index           =   1
      End
      Begin VB.Menu MnuMuestrario2 
         Caption         =   "Explosión de Pedido"
         Index           =   2
      End
      Begin VB.Menu MnuMuestrario3 
         Caption         =   "Solicitud de Etiquetas"
         Index           =   3
      End
      Begin VB.Menu SepTopMue 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRepMueTop 
         Caption         =   "Reportes"
         Begin VB.Menu MnuRepMueCarga 
            Caption         =   "Carga de Producción Mensual"
            Index           =   0
         End
         Begin VB.Menu MnuRepMueCarga 
            Caption         =   "Prendas Pendientes X Recibir"
            Index           =   1
         End
         Begin VB.Menu MnuRepMueCarga 
            Caption         =   "Existencias de Inventario"
            Index           =   2
         End
         Begin VB.Menu MnuConcetradoMue 
            Caption         =   "Concentrado Especial"
            Begin VB.Menu MnuRepMue 
               Caption         =   "Hasta 30 Modelos"
               Index           =   0
            End
            Begin VB.Menu MnuRepMue 
               Caption         =   "Hasta 60 Modelos"
               Index           =   1
            End
            Begin VB.Menu MnuRepMue 
               Caption         =   "Hasta 90 Modelos"
               Index           =   2
            End
         End
      End
   End
   Begin VB.Menu MnuSalirTOP 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "MENU"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'**************************** PROGRAMA MENU *************************************'
'********************************************************************************'
'Descripción: Programa que conforma el menú de todo el sistema para poder accesar
'             a todas las pantallas de los diferentes Menús como son: Abrir,
'             Catalogos, Expedientes, Producción, Contabilidad, etc.
'
'Observaciones: Se utilizarón controles auxiliares para la formacion del menú, una
'               de ellas es el control OCX(cPopMenu6.ocx) y la DLL(SSubTmr6.dll),
'               se deben de copiar y pegar estos dos controles en el directorio de
'               Windows la ruta es esta: C:\WINDOWS\system32 ya almacenadas
'               estas a su vez tienen que registrarse en el sistema de Windows,
'               esto es en INICIO > EJECUTAR y cuando aparezca la ventanita de
'               ejecutar escribir lo siguiente: svrreg32 cPopMenu6.ocx enseguida
'               aparecera un mensaje de que el control ha sido registrado en el
'               sistema y de nuevo volvemos a hacer el mismo procedimiento anterior
'               pero ahora para registrar la DLL esto es: svrreg32 SSubTmr6.dll
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim clrref As Long

Dim CAT    As String

Dim objAccess As Access.Application

Private Declare Function ShellExecute _
                Lib "shell32.dll" _
                Alias "ShellExecuteA" (ByVal hwnd As Long, _
                                       ByVal lpOperation As String, _
                                       ByVal lpFile As String, _
                                       ByVal lpParameters As String, _
                                       ByVal lpDirectory As String, _
                                       ByVal nShowCmd As Long) As Long

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset, rst As ADODB.Recordset

Dim MyPedido           As String, Query As String, MyStatus As String

Private NameConecction As String

Dim ConsultaCriterio   As String

Dim Error              As Boolean

Dim blRet              As Boolean, Muestra As Boolean

Dim sPDF               As String

Dim sName              As String

Private NameReport     As String, CondicionReport As String

Dim MydateInicial      As String, MyDateFinal As String

Dim Cancelado          As Integer

Dim mi_comando         As Command

Dim FechaPlan          As String

Dim registro           As Integer

Dim existe             As Integer, i As Integer

Dim param1             As String

Public usersesion      As New Procesos

Public MyError         As New clsError

Dim TColumn            As Integer

Dim vsparametros       As String
Dim Actualiza As String


Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    Me.Show
End Sub



Private Sub AvacesDiseno_Click(Index As Integer)
           Dim fAvance As AvancesProduc3

            Set fAvance = New AvancesProduc3
            'llama la pantalla del menu
            Call fAvance.Cargar(Text1.Text)
            Set fAvance = Nothing
            
            'AvancesProduc.Show vbModal
End Sub

Private Sub CotizaMail_Click(Index As Integer)

    Dim NumeroCliente As String, MyPrenda As String

    Dim preciolocal   As Integer, precioforaneo As Integer, Especial As Integer

    Dim precionuevo   As Integer, precioanterior As Integer, TPol As Integer, TPlano As Integer

    Dim fBCotizacion  As Busqueda

    'Abre los reportes de Contabilidad
    
    vsTipoCotizacion = "G"

    Select Case Index
     
        Case 1
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "Si" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es general", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                'Abrir Conexion a la Base de datos
                    
                ImprimirDocumento Me, 13, NumeroCliente & ", 'N', 'S'"
                    
            End If
            
        Case 0
                
            'Muestra la pantalla la lista de clientes existentes en la bd
            'BUSQUEDA_CLIENTES.Show vbModal
            
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "Si" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que seleccionó NO es general", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                ImprimirDocumento Me, 13, NumeroCliente & ", 'N', 'N'"
                    
            End If
            
    End Select

End Sub

Private Sub CotizaMailD_Click(Index As Integer)

    Dim NumeroCliente As String

    Dim fBCotizacion  As Busqueda
    
    vsTipoCotizacion = "D"

    'Abre los reportes de Cotizacion X Mail
    Select Case Index
     
        Case 0
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'N'"
                End If
                    
            End If
            
        Case 1
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'N'"
                End If
                    
            End If
            
        Case 2
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'N', 'N'"
                End If
                    
            End If
        
        Case 3
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'N'"
                End If
                    
            End If
        
        Case 4
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'N'"
                End If
                    
            End If
        
        Case 5
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'N', 'S', 'N'"
                End If
                    
            End If
        
    End Select

End Sub

Private Sub CotizaPM_Click(Index As Integer)

    Dim NumeroCliente As String, MyPrenda As String

    Dim preciolocal   As Integer, precioforaneo As Integer, Especial As Integer

    Dim precionuevo   As Integer, precioanterior As Integer, TPol As Integer, TPlano As Integer

    Dim fBCotizacion  As Busqueda

    'Abre los reportes de Contabilidad
    
    vsTipoCotizacion = "G"

    Select Case Index
     
        Case 1
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "Si" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es general", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                Set mi_conexion = New ADODB.Connection
                Call usersesion.conecta(mi_conexion, False)
                Set rst = New ADODB.Recordset
                    
                ImprimirDocumento Me, 13, NumeroCliente & ", 'S', 'S'"
                    
                mi_conexion.Close
                Set mi_conexion = Nothing
                    
            End If
              
        Case 0
                
            'Muestra la pantalla la lista de clientes existentes en la bd
            
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "Si" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es general", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                Set mi_conexion = New ADODB.Connection
                Call usersesion.conecta(mi_conexion, False)
                    
                ImprimirDocumento Me, 13, NumeroCliente & ", 'S', 'N'"
                    
            End If
                    
            '                mi_conexion.Close
            '                Set mi_conexion = Nothing
          
    End Select

End Sub

Private Sub CotizaPMD_Click(Index As Integer)

    Dim NumeroCliente As String

    Dim fBCotizacion  As Busqueda

    'Abre los reportes de Contabilidad
    
    vsTipoCotizacion = "D"
    
    Select Case Index
        
        Case 0
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'N'"
                End If
                     
            End If
        
        Case 1
                
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'N'"
                End If
                    
            End If
            
        Case 2
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                '                    MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'N', 'N'"
                End If
                    
            End If
        
        Case 3
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'N'"
                End If
                    
            End If
        
        Case 4
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'N'"
                End If
                    
            End If
        
        Case 5
                            
            'Muestra la pantalla la lista de clientes existentes en la bd
                
            Set fBCotizacion = New Busqueda
            'llama la pantalla del busqueda avanzada
            NameConecction = 0
            param1 = ""
            Call fBCotizacion.Cargar(NameConecction, param1)
                
            'Si se selecciono una cotizacion el valor debe ser diferente de cero
            If NameConecction = 0 Then
                    
                NumeroCliente = ""
                param1 = ""
            Else
                NumeroCliente = NameConecction
            End If
                
            If param1 = "No" Then
                    
                NumeroCliente = ""
                param1 = ""
                MsgBox "La cotización que selecciono NO es de Detalle", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If IsNumeric(NumeroCliente) Then
                    
                If MsgBox("¿Imprimir Totales?", vbYesNo + vbQuestion, "Formato") = vbYes Then
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'S'"
                Else
                    ImprimirDocumento Me, 14, NumeroCliente & ", 'S', 'S', 'N'"
                End If
                    
            End If

    End Select

End Sub

Private Sub EliminarEtiquetasTop_Click(Index As Integer)
    Set mi_conexion = New ADODB.Connection
    
    Call usersesion.conecta(mi_conexion, False)
    
    If MsgBox("¿Esta seguro que desea eliminar las etiquetas impresas?", vbYesNo + vbInformation, "Uniformes ALtima") = vbYes Then
    
     
                    
                    'Actualiza TAvances asignando FecReal, FecPlaneada y Comentarios
                    
                    Query = "Execute EliminaEtiquetas"

      
                    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, Error, False)
                    
                  
                    
                    
    MsgBox "Las etiquetas fueron eliminadas correctamente"
    
    Else
    
    MsgBox "El proceso de eliminación de etiquetas fue cancelado", vbInformation, "Uniformes Altima"
    
    End If
    
            
End Sub

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    Ajusta Me
    
    Aplicar_skin Me
    
    'Variable que trae la fecha de hoy y la va desplazando en labarra de titulo
    CAT = MENU.Caption & Space(40) & "Versión " & App.Major & "." & App.Minor & "." & App.Revision & Space(40) & "La fecha de hoy es: " & Format(Date, "long Date") + Space(20)
    
    ArmarMenus
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set oUsuario = Nothing 'Quita el objeto de la memoria

    Unload CALCULADORA
    Unload CALENDARIO
    Unload CATALOGO_DE_AGENTES
    Unload CATALOGO_DE_CLIENTES
    Unload CATALOGO_DE_FORROS
    Unload CATALOGO_DE_IMPUESTOS
    Unload CATALOGO_DE_MATERIALES
    'Unload CATALOGO_DE_PRENDAS
    Unload CATALOGO_DE_PZAS_TRAZO
    Unload CATALOGO_DE_TELAS
    Unload USUARIOS
    Unload Concentrados
    Unload PEDIDO
    Unload PERSONAL
    Unload TOTALES
    Unload COPIAPEDIDO
    Unload CANDADO
    Unload TALLAS
    Unload Facturas
    Unload PARCIALIDADES
    Unload NOTASCREDITO
    Set MENU = Nothing
End Sub

Private Sub ArmarMenus()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Text1.Text = oUsuario.Usuario 'Se le asigna el usuario al text1 que esta oculto
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    With ctlPopMenu
        .SubClassMenu Me
        .ImageList = ilsIcons
    End With
    
    ConfiguracionInicialMenu
    AsignarPermisos

    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Armar Menus"
    Err.Clear
End Sub
        
Private Sub ConfiguracionInicialMenu(Optional pActivo As Boolean = False)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Desactiva todos lo menus excepto el de salir y le pone sus respectivos iconos
    
    Error = False
    Call usersesion.Consulta("Execute BuscarModulos", mi_conexion, mi_recordset, Error, False)
    
    Do While Not mi_recordset.EOF

        If mi_recordset.Fields("ModuloId") <> 0 Then
            EstablecerAcceso mi_recordset.Fields("NombreControl") & IIf(IsNull(mi_recordset.Fields("IndiceControl")) Or Len(mi_recordset.Fields("IndiceControl")) <= 0, "", "(" & mi_recordset.Fields("IndiceControl") & ")"), pActivo, Trim(mi_recordset.Fields("ImagenControl"))
        
        End If
        
        mi_recordset.MoveNext
    Loop
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Configuración inicial menu"
    Err.Clear
End Sub

Private Sub AsignarPermisos()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Obtiene la lista de acceso al sistema para el usuario que se esta conectando al sistema Altima
        
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarPermisos " & oUsuario.UsuarioId, mi_conexion, mi_recordset, False, False)

    If mi_recordset.EOF Then
        MsgBox "El usuario no tiene asignados permisos de acceso", Box_Error, "Busqueda de permisos"

        Exit Sub

    Else

        Do While Not mi_recordset.EOF

            If mi_recordset.Fields("ModuloId") = 0 And mi_recordset.RecordCount = 1 Then
                ConfiguracionInicialMenu True

                Exit Do

            End If
            
            If mi_recordset.Fields("ModuloId") <> 0 Then
                EstablecerAcceso mi_recordset.Fields("NombreControl") & IIf(IsNull(mi_recordset.Fields("IndiceControl")) Or Len(mi_recordset.Fields("IndiceControl")) <= 0, "", "(" & mi_recordset.Fields("IndiceControl") & ")"), IIf(mi_recordset.Fields("ActivoControl") = "S", True, False)
            End If
            
            mi_recordset.MoveNext
        Loop

    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Asignación de permisos"
    Err.Clear
End Sub

Private Sub EstablecerAcceso(pMenu As String, _
                             pActivo As Boolean, _
                             Optional pIcono As String = "")

    With MENU.ctlPopMenu

        If pIcono <> "" Then
            .ItemIcon(pMenu) = ilsIcons.ListImages(pIcono).Index - 1
        End If
    
        .Enabled(pMenu) = pActivo
    End With

End Sub

Private Sub GenEtiquetasTop_Click(Index As Integer)

    Select Case Index

        Case 0
            AltaEtiquetasMuestrario.Show vbModal

      

    End Select

End Sub

Private Sub MnuAdmin_Click(Index As Integer)

    Select Case Index

        Case 0
            LstCatUsuarios.Show vbModal
            
        Case 1
            CambiaNoPedido
        
        Case 2
            CATALOGO_CLIENTESIS.Show vbModal

    End Select

End Sub

Private Sub MnuAlmacenInvFis_Click(Index As Integer)

    Select Case Index
    
        Case 0
            CaptMapeoAlmArt.Show vbModal

        Case 1
            CaptInv.Show vbModal

        Case 2
            CapturaConteosXDiferencia.Show vbModal
    End Select

End Sub

Private Sub mnuAlmacenMP_Click(Index As Integer)
  
    Select Case Index

        Case 0
            LstCatSurtirPedidos.Show vbModal
    End Select
  
End Sub

Private Sub MnuAlmacenMPMarbetes_Click(Index As Integer)

    Select Case Index

        Case 0 'Claves sin marbatear
            vsparametros = ""
        
            Call ImprimirDocumento(Me, 76, vsparametros)

        Case 1 'Marbetes por rango de clave
            MarbetesxClave.Show vbModal

        Case 2 'Marbetes por rango de folio
            MarbetesxFolio.Show vbModal

        Case 3 'Marbetes NO emitidos
            MarbetesNoEmitidos.Show vbModal
    End Select

End Sub

Private Sub MnuAlmacenMPReportesCat_Click(Index As Integer)

    Select Case Index
    
        Case 0
            ImprimirDocumento Me, 29

        Case 1
            ImprimirDocumento Me, 30

        Case 2
            ImprimirDocumento Me, 31

        Case 3
            ImprimirDocumento Me, 32
    End Select

End Sub

Private Sub MnuAlmacenMPReportesIF_Click(Index As Integer)

    Select Case Index

        Case 0
            ImprimirPreinventario.Show vbModal
    End Select

End Sub

Private Sub MnuAlmacenMPReportesIF1_Click(Index As Integer)

    Select Case Index

        Case 0 'Control diferencias de conteos
            CtrlDifCont.Show vbModal

        Case 1 'Marbetes diferencias de conteos
            MarbetesCtrlDifCont.Show vbModal

        Case 2 'Buscar Cantidades Negativas Inv. Físico en Almacén 1
            vsparametros = ""
        
            Call ImprimirDocumento(Me, 75, vsparametros)
        
        Case 3 'diferencias fisico vs teorico
            vsparametros = ""
        
            Call ImprimirDocumento(Me, 77, vsparametros)
        
        Case 4 'Existencias para actualizar en SAE
            vsparametros = ""
        
            Call ImprimirDocumento(Me, 52, vsparametros)
            
    End Select

End Sub

Private Sub MnuAplica_Click(Index As Integer)

    'Abre las distintas opciones del Menu Archivo
    Select Case Index
        
        Case 0
        
            Label1.Caption = ""
            CommonD.DialogTitle = "Buscar archivo..."
            CommonD.FileName = ""
            CommonD.Filter = "Todos los archivos|*.*"
            CommonD.ShowOpen

            If CommonD.FileName <> "" Then
                Label1.Caption = CommonD.FileName

                Dim res As Long

                res = ShellExecute(Me.hwnd, "Open", Label1.Caption, "", "", 1)
                Label1 = ""
            End If

        Case 1
            CALCULADORA.Show

        Case 2
            CALENDARIO.Show

        Case 3

            Dim objIE As Object

            Set objIE = CreateObject("InternetExplorer.Application")

            With objIE
                .Navigate "http://www.google.com.mx"
                .Visible = True
            End With

            Set objIE = Nothing
            
        Case 4
            
            sName = fFileDialogSnapshot()

            If Len(sName & vbNullString) = 0 Then Exit Sub
            ' let's use the name of the selected Snapshot file
            ' to name our converted PDF document.
            
            Dim x As Integer

            ' Debug Stress test
            For x = 1 To 1  '1000
                sPDF = Mid(sName, 1, Len(sName) - 4)
            
                blRet = ConvertReportToPDF(vbNullString, sName, sPDF & ".PDF", False, True, 0, "", "", 0, 1)
            Next x
            
        Case 5
            'depuracionBase
            FrmConsumos.Show vbModal
            
    End Select
    
End Sub

Private Sub MnuCat_Click(Index As Integer)

    'Abre los Catalopgos del Menu
    Select Case Index

        Case 0
            LstCatColores.Show vbModal

        Case 1
            LstCatForros.Show vbModal

        Case 2
            LstCatMateriales.Show vbModal

        Case 3
            frmCambioModBoton.Show vbModal
            
        Case 4
            CataPrendas.Show vbModal

        Case 5
            LstCatPzasTrazo.Show vbModal
            
        Case 6
            LstCatTelas.Show vbModal
        
        Case 7
            CATALOGO_DE_PROCESOS.Show vbModal

        Case 8
            CATALOGO_DE_RUTAS.Show vbModal
        
        Case 9
            CATALOGO_PORCCORTE.Show vbModal
        
        Case 10
            LstCatICuidado.Show vbModal

        Case 11
            LstCatFallasEntrega.Show vbModal

        Case 12
            LstCatForrosModif.Show vbModal

        Case 13
            CataPrendasModif.Show vbModal

        Case 14
            LstCatTelasModif.Show vbModal

        Case 15
            CataPrendasDesactivarProd.Show vbModal
            
    End Select
    
End Sub

Private Sub MnuCatClientes_Click(Index As Integer)
    
End Sub

Private Sub MnuCatP_Click(Index As Integer)
   
End Sub

Private Sub MnuCatMP_Click(Index As Integer)
  
    Select Case Index

        Case 0
            LstCatAlmacenes.Show vbModal
            
        Case 1
            LstCatFamArticulos.Show vbModal

        Case 2
            FrmImpCatSae.Show vbModal

        Case 3
            LstCatArticulos.Show vbModal

        Case 4
            LstCatMultialmacenes.Show vbModal
            
        Case 5
            LstCatMaterialesAMP.Show vbModal
    End Select

End Sub

Private Sub MnuCatR_Click(Index As Integer)

    Dim NumeroCliente As String
    
    'Abre los reportes de los Catalogos
    
    Select Case Index
            
        Case 0
            
            ImprimirDocumento Me, 33
            
        Case 1
            
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IMateriales"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
        Case 2
            
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IPzasTrazo"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
        Case 3
            
            FrmImprimirCatTelas.Show vbModal
            
        Case 4
            
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IProcesos"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
        Case 5
            
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IRutasProd"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
    End Select

End Sub

Private Sub MnuCatR2TOP_Click(Index As Integer)

End Sub

Private Sub MnuCatRPR_Click(Index As Integer)

    Dim prendainicial As String

    Dim prendafinal   As String

    'Abre los reportes de las prendas
    Select Case Index
        
        Case 0
                
            'Ingresa el No de Prenda para el reporte
            frmImprimirPrendasVigentes.Show vbModal
    
        Case 1
            'Ingresa el No de Prenda para el reporte
            frmImprimirPrendasVigentes.Show vbModal
                
        Case 2
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IPrendasDesc"
                CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 3
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IConsumos"
            CondicionReport = ""
                
            Muestra = MyReport(NameReport, CondicionReport)
                
            OcultaMensaje
            
        Case 4
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IPrendasDM"
                CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                
            End If
    
        Case 5
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IPrendasDG"
                CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
    End Select
    
End Sub

Private Sub MnuCatRFT_Click(Index As Integer)

    Dim prendainicial As String

    Dim prendafinal   As String

    'Abre los reportes de las prendas
    Select Case Index
        
        Case 0
                
            If MsgBox("¿Desea ver solo la prendas vigentes?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
             
                'Ingresa el No de Prenda para el reporte
                prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
                prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                        
                If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IFichaTecnica"
                    CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "' AND [FechaBaja]='0'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                        
                End If
                    
            Else
                
                'Ingresa el No de Prenda para el reporte
                prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
                prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                        
                If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IFichaTecnica"
                    CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                        
                End If
                
            End If
    
        Case 1
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IFichaTecnicaMP"
                CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 2
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IFichaTecnicaPT"
                CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 3
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IFichaTecnicaCom"
                CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 4
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IFichaTecnicaCor"
                CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 5
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IFichaTecnicaMaq"
                CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
    End Select

End Sub

Private Sub MnuCatVentas_Click(Index As Integer)

    'Abre los Catalopgos del Menu
    Select Case Index

        Case 0
            CATALOGO_DE_AGENTES.Show vbModal

        Case 1
        
            LstCatSastre.Show vbModal
        
        Case 2
            CATALOGO_CLIENTESRECEPCION.Show vbModal
            
        Case 3
            CATALOGO_CLIENTESMARKETING.Show vbModal

        Case 4
            LstCatGeneros.Show vbModal

        Case 5
            LstCatPrendas.Show vbModal

        Case 6
            LstCatComposiciones.Show vbModal

        Case 7
            LstCatPrecios.Show vbModal

        Case 8
            lstCatGerentes.Show vbModal

        Case 9
            LstCatESeguimiento.Show vbModal
    End Select

End Sub

'Private Sub MnuCatVentasP_Click(Index As Integer)
'    Select Case Index
'
'        Case 0
'            CATALOGO_PRECIOSTIPOPRENDA.Show 1
'
'        Case 1
'            CATALOGO_PRECIOSMODELOS.Show 1
'
''        Case 2
''            CATALOGO_PRECIOSPORRANGO.Show 1
'
'    End Select
'End Sub

Private Sub MnuCierreProspectosVenta_Click()
    Load LstCierreProspectosVenta
    LstCierreProspectosVenta.Show vbModal
End Sub

Private Sub MnuConta_Click(Index As Integer)

    'Abre las ventanas del Menu Contabilidad
    Select Case Index
        
        Case 1
            LstFacturas.Show vbModal

        Case 2
            PARCIALIDADES.Show vbModal

        Case 3
            LstPagos.Show vbModal

        Case 4
            LstNotasCredito.Show vbModal

        Case 5
            LstObsPedido.Show vbModal

        Case 7
            ReporteSat.Show vbModal

        Case 8
            PolizasModelo.Show vbModal

        Case 9
            VisorCFDs.Show vbModal

        Case 11
            AbrirImpresion.Show vbModal

        Case 12
            EliminaFactura

        Case 13
            EliminaParcialidad

        Case 14
            EliminaPagos

        Case 15
            EliminaNota

        Case 17

            DoctosProveedores.Show vbModal
    End Select

End Sub

Private Sub MnuContaCat_Click(Index As Integer)

    Select Case Index

        Case 0
            CATALOGO_DE_CLIENTES.Show vbModal

        Case 1
            CATALOGO_DE_IMPUESTOS.Show vbModal

        Case 2
            LstCatUMedida.Show vbModal

        Case 3
            LstCatFPago.Show vbModal
    End Select

End Sub

Private Sub MnuContaCFD_Click(Index As Integer)

    Select Case Index

        Case 0 'Tipos de Documento
            CatTiposDocto.Show vbModal

        Case 1 'Datos de la empresa
            DatosEmpresa.Show vbModal

        Case 2
            CuentasContables.Show vbModal
    End Select

End Sub

Private Sub MnuCotizaTop_Click()
    Load LstCotizaciones
    LstCotizaciones.Show vbModal
End Sub

Private Sub MnuEntradasMaq_Click(Index As Integer)
    
    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer
            
    Select Case Index
    
        Case 0
        
            Do
                MydateInicial = InputBox("Ingresa la Fecha Plan de Recepción Inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa la Fecha Plan de Recepción Final en formato DD/MM/AA")
                
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                    
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                        Cancelado = 0
                    
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                    
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If
                
            Loop Until Cancelado = 0 Or Cancelado = 2
            
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver las entradas de maquila", vbInformation, "Uniformes Altima"
            Else
                
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IEntradasMaq"
                CondicionReport = "[A.FecPlanRec] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                
                Muestra = MyReport(NameReport, CondicionReport)
                
                OcultaMensaje
                
            End If
        
        Case 1
            
            Do
                MydateInicial = InputBox("Ingresa la Fecha Real de Recepción Inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa la Fecha Real de Recepción Final en formato DD/MM/AA")
                
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                    
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                        Cancelado = 0
                    
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                    
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If
                
            Loop Until Cancelado = 0 Or Cancelado = 2
            
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver las entradas de maquila", vbInformation, "Uniformes Altima"
            Else
                
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IEntradasMaqPT"
                CondicionReport = "[A.FecRealRec] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                
                Muestra = MyReport(NameReport, CondicionReport)
                
                OcultaMensaje
                
            End If
            
    End Select
    
End Sub

Private Sub MnuExp_Click(Index As Integer)
    
End Sub

Private Sub MnuFile_Click(Index As Integer)
    
End Sub


Private Sub MnuExpedientes_Click(Index As Integer)

    'Abre las ventanas del menu Expedientes
    Select Case Index
     
        Case 0
            
            Dim fPedido As PEDIDO

            Set fPedido = New PEDIDO
            'llama la pantalla del menu
            Call fPedido.Cargar(Text1.Text)
            Set fPedido = Nothing
        
            'PEDIDO.Show vbModal

        Case 1
            
            Dim fPersonal As PERSONAL

            Set fPersonal = New PERSONAL
            'llama la pantalla del menu
            Call fPersonal.Cargar(Text1.Text)
            Set fPersonal = Nothing
            
            'PERSONAL.Show vbModal

        Case 2, 3
            
            vTipoConcentrado = IIf(Index = 2, "N", "E") '2=Normal 3=Especial
            Load Concentrados
            Concentrados.Show vbModal

        Case 4
            TOTALES.Show 0 'vbModal
            
        Case 5
            AbrirCerrarExp.Show vbModal

        Case 6
            COPIAPEDIDO.Show 1

    End Select
    
End Sub

Private Sub MnuExpedientesMuestrario_Click(Index As Integer)

    'Abre las ventanas del menu Expedientes
    Select Case Index
     
        Case 0
            
            Dim fPedido As PEDIDO

            Set fPedido = New PEDIDO
            'llama la pantalla del menu
            Call fPedido.Cargar(Text1.Text)
            Set fPedido = Nothing
        
            'PEDIDO.Show vbModal

        Case 1
            
            Dim fPersonal As PERSONAL

            Set fPersonal = New PERSONAL
            'llama la pantalla del menu
            Call fPersonal.Cargar(Text1.Text)
            Set fPersonal = Nothing
            
            'PERSONAL.Show vbModal

        Case 2, 4
            
            vTipoConcentrado = IIf(Index = 2, "E", "N") '2=Normal 3=Especial
            Load Concentrados
            Concentrados.Show vbModal

        Case 3
            TOTALES.Show 0 'vbModal
            


    End Select




End Sub

Private Sub MnuHabilitacion_Click(Index As Integer)
    
    Select Case Index
   
        Case 0
            Candado1.Show vbModal

        Case 1

            Set mi_conexion = New ADODB.Connection
    
            Call usersesion.conecta(mi_conexion, False)
    
            If MsgBox("¿Esta seguro que desea eliminar las etiquetas impresas?", vbYesNo + vbInformation, "Uniformes ALtima") = vbYes Then
                    
                'Actualiza TAvances asignando FecReal, FecPlaneada y Comentarios
                    
                Query = "Execute EliminaEtiquetas"
      
                Call usersesion.Consulta(Query, mi_conexion, mi_recordset, Error, False)
                    
                MsgBox "Las etiquetas fueron eliminadas correctamente"
    
            Else
    
                MsgBox "El proceso de eliminación de etiquetas fue cancelado", vbInformation, "Uniformes Altima"
    
            End If
    
    End Select
           
End Sub

Private Sub mnuExistTop_Click(Index As Integer)
            
    Set mi_conexion = New ADODB.Connection
    
    Call usersesion.conecta(mi_conexion, False)

    If MsgBox("Este proceso exporta las existencias del Almacén de apartados y a la Empresa de prueba ¿Deseas continuar?", vbYesNo + vbInformation, "Uniformes Altima S.A de C.V.") = vbYes Then

    
                Query = "Execute ExportaInventariosAMP"
      
                Call usersesion.Consulta(Query, mi_conexion, mi_recordset, Error, False)
                            
            Dim ret As String
            ret = Shell("rundll32.exe url.dll,FileProtocolHandler " & ("C:\UpdateAltima\ActualizaInvAMP.bat"))
    
                MsgBox "Las existencias han sido exportadas correctamente"
    Else
  MsgBox "¡El proceso de exportación fue cancelado!", vbError + vbExclamation + vbApplicationModal, "Uniformes Altima S.A. de C.V."
  
    End If

End Sub



Private Sub MnuMuestrario0_Click(Index As Integer)
CANDADO2.Show vbModal

End Sub

Private Sub MnuMuestrario1_Click(Index As Integer)
TALLAS.Show 'vbModal
End Sub

Private Sub MnuMuestrario2_Click(Index As Integer)

    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
    Dim m As Integer, i As Integer, registro As Integer, limiteprograma As Integer
    If MyPedido <> "" Then
    
        Set mi_recordset = New ADODB.Recordset
        Set mi_conexion = New ADODB.Connection
        Call usersesion.conecta(mi_conexion, False)
        
        
        Call usersesion.Consulta("Execute Consulta634 '" & MyPedido & "'", mi_conexion, mi_recordset, False, False)
        
        '  Set Label8.DataSource = mi_recordset
        '   Label8.DataField = "StatusPedido"
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "El Pedido No: " & MyPedido & " que quiere modificar no existe o ha cambiado su Status", vbCritical, "Error al Modificar el Pedido"
            'Text1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
            
        Else
            
            ' Cambia el estatus de la tela y asigna ruta X999
            Query = "Execute Actualizar185 "
            Query = Query & "'" & MyPedido & "'"
            
            Set mi_comando = New ADODB.Command
                 
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

            Set mi_comando = Nothing
            
         ' Agrega avances de produccion
         
            
            
            
            
            
            
            
            
            
            
            
    Dim PROGRAMA As String
    PROGRAMA = "X999"
    Dim existe As Integer
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    If PROGRAMA = "X999" Then
            
            
     
         
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta721 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
        
        existe = 0
        existe = mi_recordset.RecordCount
        
        If existe > 0 Then
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            Dim rst As ADODB.Recordset
            'Dim mi_comando As ADODB.Command
           ' Dim m As Integer, i As Integer, registro As Integer, limiteprograma As Integer
                        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta722 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
            
            While Not mi_recordset.EOF
                'Consulta para saber si el programa es el mismo en todo el pedido
                
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta723 '" & mi_recordset("NoPedido").value & "'", mi_conexion, rst, False, False)
                
                limiteprograma = rst.RecordCount
                    
                rst.Close
                Set rst = Nothing
                
                If limiteprograma >= 2 Then
                    limiteprograma = 2
                    MsgBox "El pedido: " & mi_recordset("NoPedido").value & " tiene programas distintos capturados" & vbCrLf & vbCrLf & _
                    "¡Por favor checa que los modelos del pedido tengan el mismo programa" & vbCrLf & _
                    "en la pantalla de Asignación de Ruta y Programa X Pedido!", vbCritical, "Uniformes ALtima"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    mi_conexion.Close
                    Set mi_conexion = Nothing
                    Exit Sub
                Else
                    limiteprograma = 1
                End If
                
                mi_recordset.MoveNext
            Wend
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If limiteprograma = 2 Then
                MsgBox "La Explosion de Archivos no se llevo acabo." & vbCrLf & vbCrLf & _
                "¡Verifica que los modelos del pedido tengan el mismo programa!"
                limiteprograma = 1
                mi_conexion.Close
                Set mi_conexion = Nothing
                Exit Sub
            End If
            
           ' Dim MyPedido As String
            
            'Consulta para saber si el programa existe
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta724 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
            
            Set Label2.DataSource = mi_recordset
            Label2.DataField = "NoPedido"
            Set Label3.DataSource = mi_recordset
            Label3.DataField = "Consec"
            Set Label4.DataSource = mi_recordset
            Label4.DataField = "CveRuta"
            Set Label6.DataSource = mi_recordset
            Label6.DataField = "CvePrenda"
            Set Label18.DataSource = mi_recordset
            Label18.DataField = "Observaciones"
            
            m = mi_recordset.RecordCount
          
            FProceso.Visible = True
            LbProceso.Caption = " Espere un momento por favor."
            LbCaso.Caption = "Realizando Explosión de Archivos..."
            'Entra al procedimiento
            Set_Barra
            
            For i = 1 To m
                'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
                
                If i <= m Then
                    DibujaBarra (i / m)
                End If
                
                MyPedido = Label2
                
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta725 " & Label4, mi_conexion, rst, False, False)
                
                Set Label5.DataSource = rst
                Label5.DataField = "CveProceso"
                
                While Not rst.EOF
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Agregar122 "
                    Query = Query & "'" & Label2 & "',"
                    Query = Query & "" & Label5 & ","
                    Query = Query & "" & Label3 & ","
                    Query = Query & "" & Label6 & ","
                    Query = Query & "'" & Label18 & "'"
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    
                    Set mi_comando = Nothing
                    
                    rst.MoveNext
                Wend
                
                rst.Close
                Set rst = Nothing
                
                mi_recordset.MoveNext
                
                If MyPedido <> Label2 Then
                    
                    'Actualiza el status del pedido
                    
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Actualizar146 "
                    Query = Query & "'R',"
                    Query = Query & "'" & MyPedido & "',"
                    Query = Query & "'P'"
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    
                    Set mi_comando = Nothing
                    
                End If
                
                
            Next
                  
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            FProceso.Visible = False
                
            If registro > 0 Then
                MsgBox "La explosión de archivos se ha generado satisfactoriamente", vbInformation, "Uniformes Altima"
            End If
            
        Else
            MsgBox "El pedido que seleccionaste ya esta explosionado" & vbCrLf & _
            "¡Revisa que el pedido sea correcto!", vbCritical, "Uniformes Altima"
            existe = 0
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    Else
        existe = 0
    End If

    mi_conexion.Close
    Set mi_conexion = Nothing
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
            
     End If
            
            
    Else
    
    MsgBox "Se ha cancelado el proceso de explosión de pedido", vbCritical, "UNIFORMES ALTIMA"
    

    End If

End Sub

Private Sub MnuMuestrario3_Click(Index As Integer)
AltaEtiquetasMuestrario.Show vbModal


End Sub

Private Sub MnuPresentaciones_Click()
    LstCatPresentaciones.Show vbModal
End Sub

Private Sub MnuProd_Click(Index As Integer)

    'Abre las diferentes ventanas del menu Produccion
    Select Case Index
        
        Case 0
            'Genera todos los dias del año _
             de acuerdo al año introducido
            GeneraCalendario
                
        Case 1
            PEDIDOMUESTRAS.Show 'vbModal
             
        Case 2
            CANDADO.Show 'vbModal
            
        Case 3
            Cambiosfechas.Show 'vbModal

        Case 4
            TALLAS.Show 'vbModal
            
        Case 5
            MUESTRAS.Show 'vbModal
            
        Case 6
            CONTROLPEDIDOS.Show
            
        Case 7
            RUTAESTANDAR.Show 'vbModal
            
        Case 8
            'Explosiona los archivos despues de la asiganacion de la ruta estandar
            
            ExplosionArchivos
        
        Case 9
            'Permitir explosionar pedido
            
            frmPermitirExplosionar.Show vbModal
        
        Case 10
            CARGAPROD.Show 'vbModal
        
        Case 11

            'CAPTURAHRS.Show vbModal
            Dim fCapHrs As CAPTURAHRS

            Set fCapHrs = New CAPTURAHRS
            'llama la pantalla del menu
            Call fCapHrs.Cargar(Text1.Text)
            Set fCapHrs = Nothing
            
        Case 12
            
            Dim fPrograma As PROGRAMAPROD

            Set fPrograma = New PROGRAMAPROD
            'llama la pantalla del menu
            Call fPrograma.Cargar(Text1.Text)
            Set fPrograma = Nothing
            
        Case 13
            GeneraProgTrazoyF
        
        Case 14
            
            Dim fOP As OP_TELASF

            Set fOP = New OP_TELASF
            'llama la pantalla del menu
            Call fOP.Cargar(Text1.Text)
            Set fOP = Nothing
        
        Case 15
            SalidasMaquila
            
        Case 16
            
            Dim fAvance As AvancesProduc

            Set fAvance = New AvancesProduc
            'llama la pantalla del menu
            Call fAvance.Cargar(Text1.Text)
            Set fAvance = Nothing
            
            'AvancesProduc.Show vbModal
        Case 17
            Prendasxrecibir.Show
        
        Case 18
            EntradasMaquila
            
        Case 19
            
            Dim fPedVen As PedidoXVencer

            Set fPedVen = New PedidoXVencer
            'llama la pantalla del menu
            Call fPedVen.Cargar(Text1.Text)
            Set fPedVen = Nothing
            
            'PedidoXVencer.Show vbModal
        Case 20
            AVANCESPROD1.Show 'vbModal
            
        Case 21
            LiberacionPedidos
           
        Case 22
            HOJATONOS.Show 'vbModal
        
        Case 23
            'CALCULAHORAS.Show ' vbModal
            frmEtiquetas.Show vbModal
          
        Case 24
            PedidosEntregadosP.Show vbModal
        
        Case 25
            PedidosEntregadosT.Show vbModal
            
        Case 26 'Cancelar Pedido Entregado Totalmente
            CanPedEntregadoT.Show vbModal

            
    End Select
    
End Sub

Private Sub MnuProdRep_Click(Index As Integer)

    Select Case Index
  
        Case 0
            frmImprimirControlMueXPed.Show vbModal

        Case 1
            frmImprimirControlExpXPed.Show vbModal

        Case 2
            frmImprimirPedListosEntrega.Show vbModal

        Case 3
            frmImprimirPedETotPar.Show vbModal

        Case 4
           frmCargaProdMens.Show vbModal

            
    End Select

End Sub

Private Sub MnuPropuestaTop_Click()
    
    PPrendas.Show vbModal

End Sub

Private Sub MnuProspectosVenta_Click()
    LstCatProspectosVenta.Show 1
End Sub

Private Sub MnuRepConta_Click(Index As Integer)

    Dim MyFactura     As String

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Dim Ex            As Excel.Application

    Dim Wb            As Excel.Workbook

    Dim Ws            As Excel.Worksheet

    Dim Fila          As Integer

    Dim i             As Integer, a As Integer

    Dim consul        As String

    Dim FImpresion    As New DoctoImprimir 'ist091209

    Dim TipoImpresion As Integer 'ist091209

    'Abre los reportes de Contabilidad
    Select Case Index

        Case 0, 1
            LstRepFacturas.Show vbModal
            
        Case 2
            MyFactura = ""
            TipoImpresion = 0
            Call FImpresion.Cargar(MyFactura, TipoImpresion, 2)
                                    
            If Trim(MyFactura) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                If IsNumeric(MyFactura) Then
                    
                    Set objAccess = New Access.Application

                    On Error Resume Next

                    With objAccess
                        .OpenCurrentDatabase (Path_BD_Reportes), False
                        .Visible = False

                        If TipoImpresion = 0 Then
                            .DoCmd.OpenReport "IParcialidades ConFormato", acViewPreview, , "NoParcialidad=" & MyFactura & ""
                        Else
                            .DoCmd.OpenReport "IParcialidades", acViewPreview, , "NoParcialidad=" & MyFactura & ""
                        End If

                        .DoCmd.Maximize
                        .Application.Visible = True
                    End With
                
                    'Liberamos la referencia
                    Set objAccess = Nothing
                    
                Else
                    MsgBox "El valor que introdujo no es númerico, por favor introduzca un valor númerico.", vbCritical, "Valor no númerico"
                End If
                    
            End If
            
        Case 3, 4
            LstRepNotasCredito.Show vbModal
        
        Case 5

            If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
                'Ingresa el No de Cliente para el reporte
                MyFactura = InputBox("Ingresa  el No. del Cliente", Space(22) & "¡Uniformes Altima ! ")
                                    
                If Trim(MyFactura) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                    
                    If IsNumeric(MyFactura) Then
                    
                        Set objAccess = New Access.Application

                        On Error Resume Next

                        With objAccess
                            .OpenCurrentDatabase (Path_BD_Reportes), False
                            .Visible = False
                            .DoCmd.OpenReport "IDocumentosClientes", acViewPreview, , "[TFacturas.NumCliente]= " & MyFactura & ""
                            .DoCmd.Maximize
                            .Application.Visible = True
                        End With
                
                        'Liberamos la referencia
                        Set objAccess = Nothing
                        
                    Else
                        
                        MsgBox "El valor que introdujo no es númerico, por favor introduzca un valor númerico.", vbCritical, "Valor no númerico"
                        
                    End If
                    
                End If
        
            End If
        
        Case 6

            If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
                'Ingresa el No de Cliente para el reporte
                MyFactura = InputBox("Ingresa  el No. del Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
                If Trim(MyFactura) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                
                    Set objAccess = New Access.Application

                    On Error Resume Next

                    With objAccess
                        .OpenCurrentDatabase (Path_BD_Reportes), False
                        .Visible = False
                        .DoCmd.OpenReport "IDocumentosClientes", acViewPreview, , "[TFacturas.NoPedido]= '" & MyFactura & "'"
                        .DoCmd.Maximize
                        .Application.Visible = True
                    End With
            
                    'Liberamos la referencia
                    Set objAccess = Nothing
                    
                End If
        
            End If
        
        Case 7
            
            Do
            
                MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
                
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "dd/mm/yyyy")
                    Cancelado = 0
                    
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "dd/mm/yyyy")
                        Cancelado = 0
                    
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                    
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
            
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                
                Set Ex = New Excel.Application
                Set Wb = Ex.Workbooks.Add
                Set Ws = Wb.Worksheets(1)
                
                Set mi_conexion = New ADODB.Connection
                Call usersesion.conecta(mi_conexion, False)
               
                Me.MousePointer = 11
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta719 '" & Format(MydateInicial, "yyyymmdd") & "','" & Format(MyDateFinal, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                
                If Not mi_recordset.EOF Then
                    a = mi_recordset.RecordCount
                    Fila = 1

                    For i = 0 To mi_recordset.Fields.count - 1
                        Ws.Cells(Fila, i + 1) = mi_recordset.Fields(i).Name
                        Ws.Cells(Fila, i + 1).Interior.ColorIndex = 6
                    Next i

                    Fila = 2

                    Do While Not mi_recordset.EOF
                        
                        'Barra de Estado del porcentaje que se & _
                         va recorriendo de acuerdo al guardado

                        If Fila <= a Then
                            DibujaBarra (Fila / a)
                        End If
                        
                        For i = 0 To mi_recordset.Fields.count - 1
                        
                            Ws.Cells(Fila, i + 1) = mi_recordset.Fields(i)
                            Ws.Cells(Fila, i + 1).Borders.LineStyle = 1 'Estilo del borde y linea
                            
                        Next i

                        mi_recordset.MoveNext
                        Fila = Fila + 1
                    Loop
                    
                    Ws.Columns(4).NumberFormat = "DD/MM/YYYY"

                    'Automatiza el ancho y largo de las celdas
                    Ex.Selection.CurrentRegion.Columns.AutoFit
                    Ex.Selection.CurrentRegion.Rows.AutoFit
                    
                    MsgBox "Finalizó la exportación de Excel", vbExclamation + vbOKOnly, "Exportación"
                    mi_recordset.Close
                    mi_conexion.Close
                    
                    'Desplgamos y abrimos el doc. de excel y los controles
                    Ex.Visible = True
                    Ex.UserControl = True
                    
                    ' limpiamos las referencias de Excel
                    Set Wb = Nothing
                    Set Ws = Nothing
                    Set Ex = Nothing
                
                Else
                    mi_recordset.Close
                    mi_conexion.Close
                    MsgBox "No hay resgistros que mostrar", vbCritical, "Uniformes Altima"
                End If
                
                Me.MousePointer = 1
                
            End If
        
        Case 8
            
            Do
            
                MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
                
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "dd/mm/yyyy")
                    Cancelado = 0
                    
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "dd/mm/yyyy")
                        Cancelado = 0
                    
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                    
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
            
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
            
                Set Ex = New Excel.Application
                Set Wb = Ex.Workbooks.Add
                Set Ws = Wb.Worksheets(1)
                
                Set mi_conexion = New ADODB.Connection
                Call usersesion.conecta(mi_conexion, False)
                
                Me.MousePointer = 11
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta720 '" & Format(MydateInicial, "yyyymmdd") & "','" & Format(MyDateFinal, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                
                If Not mi_recordset.EOF Then
                    a = mi_recordset.RecordCount
                    Fila = 1

                    For i = 0 To mi_recordset.Fields.count - 1
                        Ws.Cells(Fila, i + 1) = mi_recordset.Fields(i).Name
                        Ws.Cells(Fila, i + 1).Interior.ColorIndex = 6
                    Next i

                    Fila = 2

                    Do While Not mi_recordset.EOF
                        
                        'Barra de Estado del porcentaje que se & _
                         va recorriendo de acuerdo al guardado

                        If Fila <= a Then
                            DibujaBarra (Fila / a)
                        End If
                        
                        For i = 0 To mi_recordset.Fields.count - 1
                        
                            Ws.Cells(Fila, i + 1) = mi_recordset.Fields(i)
                            Ws.Cells(Fila, i + 1).Borders.LineStyle = 1 'Estilo del borde y linea
                            
                        Next i

                        mi_recordset.MoveNext
                        Fila = Fila + 1
                    Loop
                    
                    Ws.Columns(5).NumberFormat = "DD/MM/YYYY"

                    'Automatiza el ancho y largo de las celdas
                    Ex.Selection.CurrentRegion.Columns.AutoFit
                    Ex.Selection.CurrentRegion.Rows.AutoFit
                    
                    MsgBox "Finalizó la exportación de Excel", vbExclamation + vbOKOnly, "Exportación"
                    mi_recordset.Close
                    mi_conexion.Close
                    
                    'Desplgamos y abrimos el doc. de excel y los controles
                    Ex.Visible = True
                    Ex.UserControl = True
                    
                    ' limpiamos las referencias de Excel
                    Set Wb = Nothing
                    Set Ws = Nothing
                    Set Ex = Nothing
                
                Else
                    mi_recordset.Close
                    mi_conexion.Close
                    MsgBox "No hay resgistros que mostrar", vbCritical, "Uniformes Altima"
                End If
                    
                Me.MousePointer = 1
                
            End If

        Case 9 'Facturas Desglosadas
            Load RepFactDesglozadas
            RepFactDesglozadas.Show

        Case 10 ' Resumen de Prendas Facturadas
            Load RepRePrenFact
            RepRePrenFact.Show

        Case 11 ' Resumen de Prendas Especiales
            Load RepRePrenEsp
            RepRePrenEsp.Show

        Case 12 ' Control de Expedientes
            Load RepControlExp
            RepControlExp.Show

        Case 13 ' Saldo por cliente
            Load frmImprimirCarteraCobranza
            frmImprimirCarteraCobranza.Show
            
        Case 14 ' Pedidos Vs. Facturación
            Load RepPedVsFact
            RepPedVsFact.Show
            
        Case 15 ' Pagos recibidos
            Load frmImprimirPagosRecibidos
            frmImprimirPagosRecibidos.Show
    End Select
    
End Sub

Private Sub MnuRepE_Click(Index As Integer)
    
End Sub

Private Sub MnuRepEXR_Click(Index As Integer)
    
End Sub

Private Sub MnuRepEXS_Click(Index As Integer)
    
End Sub

Private Sub MnuDiCat_Click(Index As Integer)

    Select Case Index

        Case 0
            LstCatMarcas.Show vbModal

        Case 1
            LstCatColores.Show vbModal

        Case 2
            LstCatMateriales.Show vbModal

        Case 3
            LstCatPzasTrazo.Show vbModal

        Case 4
            LstCatForros.Show vbModal

        Case 5
            LstCatTelas.Show vbModal

        Case 6
            LstCatGeneros.Show vbModal

        Case 7
            LstCatPrendas.Show vbModal

        Case 8
            frmCambioModBoton.Show vbModal

        Case 9
            CataPrendasModif.Show vbModal
            Case 10
            CataPrendasDesactivarDis.Show
            
    End Select

End Sub

Private Sub MnuRepDi_Click(Index As Integer)

End Sub

Private Sub MnuRepDiCat_Click(Index As Integer)

    Dim NumeroCliente As String
    
    Select Case Index

        Case 2
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IMateriales"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
        Case 3
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IPzasTrazo"
            CondicionReport = ""
            
            Muestra = MyReport(NameReport, CondicionReport)
            
            OcultaMensaje
            
        Case 4 'Forros
            ImprimirDocumento Me, 33
            
        Case 5 'Telas
            FrmImprimirCatTelas.Show vbModal
            
        Case 6 'Familias de Géneros
            ImprimirDocumento Me, 17

        Case 7 'Familias de Prendas
            ImprimirDocumento Me, 15
    End Select

End Sub

Private Sub MnuRepDiPreCat_Click(Index As Integer)

    Dim prendainicial As String

    Dim prendafinal   As String

    'Abre los reportes de las prendas
    Select Case Index
        
        Case 0
            'Ingresa el No de Prenda para el reporte
            frmImprimirPrendasVigentes.Show vbModal
    
        Case 1
            MuestraMensaje
            'llama la pantalla del Espera para abrir el reporte
            NameReport = "IConsumos"
            CondicionReport = ""
                
            Muestra = MyReport(NameReport, CondicionReport)
                
            OcultaMensaje
            
        Case 2
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IPrendasDM"
                CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                
            End If
    
        Case 3
            'Ingresa el No de Prenda para el reporte
            prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
            prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IPrendasDG"
                CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 4
                
            If MsgBox("¿Desea ver solo la prendas vigentes?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
             
                'Ingresa el No de Prenda para el reporte
                prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
                prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                        
                If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IFichaTecnica"
                    CondicionReport = "[NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "' AND [FechaBaja]='0'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                        
                End If
                    
            Else
                
                'Ingresa el No de Prenda para el reporte
                prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
                prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")
                                        
                If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IFichaTecnica"
                    CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                        
                End If
                
            End If
                
    End Select

End Sub

Private Sub MnuRepMue_Click(Index As Integer)
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta744 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            'Abre los reportes del Concentrado Especial
            Select Case Index
                
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                        
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                            
                Case 2
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoE70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
        
            End Select

        End If
    End If




End Sub

Private Sub MnuRepMueCarga_Click(Index As Integer)
Select Case Index

    Case 0
    
    frmCargaMueMens.Show vbModal
    Case 1
    frmImprimirControlMueXPedMue.Show vbModal
    Case 2
    FrmImprimirMuestrarioModelo.Show vbModal
    
    Case 3
    
    

End Select
End Sub

Private Sub MnuRepPAyudaTOP_Click()
    vCtlTipoAyudaVisual = "Produccion"
    frmImprimirAyudaVisual.Show 1
End Sub

Private Sub MnuRepPExp_Click(Index As Integer)
    
    Select Case Index
        
        Case 0

            Dim MyDate As String

            Do
                MyDate = InputBox("Ingresa una fecha en formato DD/MM/AA")

                If IsDate(MyDate) Then
                    MyDate = Format(MyDate, "DD/MM/YYYY")
                Else
                    MsgBox "Debes ingresar una fecha especifica", vbCritical, "Fecha Erronea"
                End If

            Loop Until IsDate(MyDate) Or Trim(MyDate) = ""

            If Trim(MyDate) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "ICierrePed"
                CondicionReport = "[TCierrePed.FechaRecepcion]='" & MyDate & "'"
                
                Muestra = MyReport(NameReport, CondicionReport)
                
                OcultaMensaje
                               
            End If

        Case 1

            Dim Mes  As Integer

            Dim anio As Integer
            
            Do
                MyDate = ""
                Mes = InputBox("Ingresa el mes en numero")

                If IsNumeric(Mes) Then
                    MyDate = "01/" & Mes & "/"
                    anio = InputBox("Ingresa el año en numero de cuatro digitos(2007)")

                    If IsNumeric(anio) Then
                        MyDate = MyDate & anio
                        MyDate = Format$(MyDate, "dd/mm/yyyy")
                    Else
                        MsgBox "Debes ingresar un año en formato de numero", vbCritical, "Uniformes Altima"
                    End If

                Else
                    MsgBox "Debes ingresar un mes en formato de numero", vbCritical, "Uniformes Altima"
                End If

            Loop Until IsDate(MyDate) Or Trim(MyDate) = ""

            If Trim(MyDate) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                MyDate = "???" & Mid(MyDate, 4, Len(MyDate))
                
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "ICierrePedFechas"
                CondicionReport = "[FechaRecepcion] like '" & MyDate & "'"
                
                Muestra = MyReport(NameReport, CondicionReport)
                
                OcultaMensaje
                
            End If
    
    End Select
    
End Sub

Private Sub MnuRepP_Click(Index As Integer)
    
    Select Case Index

        Case 0
                
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IIdentificacion"
                CondicionReport = "[TPedidos.NoPedido]='" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                   
            End If
    
        Case 1
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Len(Trim(MyPedido)) <= 0 Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                ImprimirDocumento Me, 43, "'" & MyPedido & "'"
            End If
            
    End Select

End Sub

Private Sub MnuRepPLiberadosTOP_Click()
                          
    MuestraMensaje
    'llama la pantalla del Espera para abrir el reporte
    NameReport = "IPedidoLiberado"
    CondicionReport = ""
    
    Muestra = MyReport(NameReport, CondicionReport)
    
    OcultaMensaje
                           
End Sub

Private Sub MnuRepPMuestrasA_Click(Index As Integer)
    
    Select Case Index

        Case 0
            FrmImprimirRepProdMuestrasAltima.Show vbModal
        
        Case 1
        
        Case 2
        
    End Select

End Sub

Private Sub MnuRepPOP_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim MyConsec As String
    
    Select Case Index

        Case 0
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Almacen"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                CondicionReport = "[NoPedido]= '" & MyPedido & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                  
            End If
                
        Case 1
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                                    
            MyConsec = InputBox("Ingresa  el No. de Consecutivo", Space(22) & "¡Uniformes Altima ! ")
                
            If Not IsNumeric(MyConsec) Then
                MsgBox "El consecutivo debe ser numerico", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If Trim(MyPedido) = "" Or Trim(MyConsec) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Almacen"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "' AND [TPedXMod.Consec]= " & MyConsec & ""
                CondicionReport = "[NoPedido]= '" & MyPedido & "' AND [Consec]= " & MyConsec & ""
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
        
        Case 2
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Altima"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                CondicionReport = "[NoPedido]= '" & MyPedido & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
        
            End If
                
        Case 3
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                                    
            MyConsec = InputBox("Ingresa  el No. de Consecutivo", Space(22) & "¡Uniformes Altima ! ")
                
            If Not IsNumeric(MyConsec) Then
                MsgBox "El consecutivo debe ser numerico", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If Trim(MyPedido) = "" Or Trim(MyConsec) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Altima"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "' AND [TPedXMod.Consec]= " & MyConsec & ""
                CondicionReport = "[NoPedido]= '" & MyPedido & "' AND [Consec]= " & MyConsec & ""
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 4
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Maquila"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                CondicionReport = "[NoPedido]= '" & MyPedido & "'"
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
            
        Case 5
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                                    
            MyConsec = InputBox("Ingresa  el No. de Consecutivo", Space(22) & "¡Uniformes Altima ! ")
                
            If Not IsNumeric(MyConsec) Then
                MsgBox "El consecutivo debe ser numerico", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
                
            If Trim(MyPedido) = "" Or Trim(MyConsec) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IOrden Maquila"
                'CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "' AND [TPedXMod.Consec]= " & MyConsec & ""
                CondicionReport = "[NoPedido]= '" & MyPedido & "' AND [Consec]= " & MyConsec & ""
                    
                'Muestra = MyReport(NameReport, CondicionReport)
                Muestra = MyReport2(NameReport, CondicionReport)
                    
                OcultaMensaje
                
            End If
                
    End Select
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Impresión Ordenes Producción"
    Err.Clear
End Sub

Private Sub MnuRepPAyuda5_Click(Index As Integer)

    Select Case Index

        Case 0
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAyuda Visual-5(1,2,3,4)"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
        
        Case 1
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAyuda Visual-5(5,6,7,8)"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 2
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAyuda Visual-5(9,10)"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
    End Select
    
End Sub

Private Sub MnuRepPAyuda8_Click(Index As Integer)
    
    Select Case Index

        Case 0
                        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAVCoord1y2"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 1
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAVCoord3y4"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 2
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAVCoord5y6"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 3
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAVCoord7y8"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 4
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IAVCoord9y10"
                CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
    End Select
    
End Sub

Private Sub MnuRepPEtiquetas_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    Set mi_recordset = New ADODB.Recordset
    
    Select Case Index

        Case 0
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                Call usersesion.Consulta("Execute ValidarEtiquetas '" & MyPedido & "','N'", mi_conexion, mi_recordset, False, False)
                    
                If mi_recordset.EOF Then
                    MsgBox "El pedido " & MyPedido & " NO tiene normales.", Box_Error, "Impresión Etiquetas Normales"

                    Exit Sub

                Else
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IEtiquetasN"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                End If
            End If

        Case 1
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                Call usersesion.Consulta("Execute ValidarEtiquetas '" & MyPedido & "','E'", mi_conexion, mi_recordset, False, False)
                    
                If mi_recordset.EOF Then
                    MsgBox "El pedido " & MyPedido & " NO tiene especiales.", Box_Error, "Impresión Etiquetas Especiales"

                    Exit Sub

                Else
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IEtiquetasE"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                End If
            End If

        Case 2
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                Call usersesion.Consulta("Execute ValidarEtiquetas '" & MyPedido & "','P'", mi_conexion, mi_recordset, False, False)
                    
                If mi_recordset.EOF Then
                    MsgBox "El pedido " & MyPedido & " NO tiene personalizadas.", Box_Error, "Impresión Etiquetas Personalizadas"

                    Exit Sub

                Else
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IEPersonalizada"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                    Muestra = MyReport(NameReport, CondicionReport)
                        
                    OcultaMensaje
                End If
            End If

    End Select
    
    mi_conexion.Close
    Set mi_conexion = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Impresión Etiquetas"
    Err.Clear
End Sub

Private Sub MnuRepPBultos_Click(Index As Integer)
    
    Select Case Index

        Case 0
        
            'Ingresa el No de Pedido para el reporte
            MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(MyPedido) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IControl Bultos"
                CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 1

            Dim paginas As Integer, a As Integer
            
            'Ingresa el No de Pedido para el reporte
            paginas = InputBox("¿Cuántas veces quiere imprimir el reporte de bultos?", "Número de impresiones", "1")
                
            If Trim(paginas) = "" Then
                MsgBox "Se ha cancelado la acción para imprimir el reporte", vbInformation, "Uniformes Altima"
            Else

                If IsNumeric(paginas) Then
                        
                    'ist10909 Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
                    Set objAccess = GetObject(Path_BD_Reportes)

                    On Error Resume Next

                    With objAccess
                        
                        For a = 1 To paginas
                            .DoCmd.OpenReport "IControl BultosB", acViewNormal
                        Next a
                        
                        '.DoCmd.OpenReport "IControl Bultos", acViewPreview, , "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        .DoCmd.OutputTo acOutputReport, "IControl BultosB", "Snapshot Format (*.snp)", "C:\Pedido.snp", True
                          
                        'cierra la aplicacion
                        .Application.CloseCurrentDatabase
                        
                    End With
                
                    'Liberamos la referencia
                    Set objAccess = Nothing
                        
                Else
                    MsgBox "Escriba un número entero", vbCritical, "Uniformes Altima"
                End If
                
            End If
    
    End Select
    
End Sub

Private Sub MnuRepPMuestras_Click(Index As Integer)

    Dim muestrainicial As String

    Dim muestrafinal   As String

    'Abre los reportes de las muestras
    Select Case Index
        
        Case 0
            'Ingresa el No de Prenda para el reporte
            muestrainicial = InputBox("Ingresa  el No. de Muestra inicial", Space(22) & "¡Uniformes Altima ! ")
            muestrafinal = InputBox("Ingresa  el No. de Muestra final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(muestrainicial) = "" Or Trim(muestrafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IMuestras"
                CondicionReport = "[TMuestras.NoMuestra] Between '" & muestrainicial & "' AND '" & muestrafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 1
            'Ingresa el No de Prenda para el reporte
            muestrainicial = InputBox("Ingresa  el No. de Muestra inicial", Space(22) & "¡Uniformes Altima ! ")
            muestrafinal = InputBox("Ingresa  el No. de Muestra final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(muestrainicial) = "" Or Trim(muestrafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IMuestrasA"
                CondicionReport = "[TMuestras.NoMuestra] Between '" & muestrainicial & "' AND '" & muestrafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 2
                
            'Ingresa el No de Prenda para el reporte
            muestrainicial = InputBox("Ingresa  el No. de Muestra inicial", Space(22) & "¡Uniformes Altima ! ")
            muestrafinal = InputBox("Ingresa  el No. de Muestra final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(muestrainicial) = "" Or Trim(muestrafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IMuestrasM"
                CondicionReport = "[TMuestras.NoMuestra] Between '" & muestrainicial & "' AND '" & muestrafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 3
            'Ingresa el No de Prenda para el reporte
            muestrainicial = InputBox("Ingresa  el No. de Muestra inicial", Space(22) & "¡Uniformes Altima ! ")
            muestrafinal = InputBox("Ingresa  el No. de Muestra final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(muestrainicial) = "" Or Trim(muestrafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IMuestrasRXM"
                CondicionReport = "[TMuestras.NoMuestra] Between '" & muestrainicial & "' AND '" & muestrafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
        Case 4
            'Ingresa el No de Prenda para el reporte
            muestrainicial = InputBox("Ingresa  el No. de Muestra inicial", Space(22) & "¡Uniformes Altima ! ")
            muestrafinal = InputBox("Ingresa  el No. de Muestra final", Space(22) & "¡Uniformes Altima ! ")
                                    
            If Trim(muestrainicial) = "" Or Trim(muestrafinal) = "" Then
                MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IMuestrasXTela"
                CondicionReport = "[M.NoMuestra] Between '" & muestrainicial & "' AND '" & muestrafinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
    End Select

End Sub

Private Sub MnuRepPPrograma_Click(Index As Integer)

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer
                
    Select Case Index

        Case 0
            
            Do
                MydateInicial = InputBox("Ingresa un programa inicial")
                MyDateFinal = InputBox("Ingresa un programa Final")
                    
                If MydateInicial <> "" Then
                    Cancelado = 0
                        
                    If MyDateFinal <> "" Then
                        Cancelado = 0
                    Else
                        Cancelado = 2
                    End If
                    
                Else
                    Cancelado = 2
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
                
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IProgTrazo"
                CondicionReport = "[PM.Programa] Between '" & MydateInicial & "' AND '" & MyDateFinal & "'"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 1
            
            Do
                MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
                    
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                        
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                        Cancelado = 0
                        
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                        
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                    
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                    
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
                
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IProgTrazoF"
                CondicionReport = "[A.FecPlaneada] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 2
            
            Do
                MydateInicial = InputBox("Ingresa una fecha en formato DD/MM/AA")
                    
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                    
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                    
                Else
                    MsgBox "      La fecha que ingresaste no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien la fecha!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
                
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IProgCorte"
                CondicionReport = "[A.FecPlaneada]= #" & MydateInicial & "#"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
    
        Case 3
            
            Do
                MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
                    
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                        
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                        Cancelado = 0
                        
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                        
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                    
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                    
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
                
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IProgFyF"
                CondicionReport = "[A.FecPlaneada] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
            
        Case 4
            
            Do
                MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
                MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
                    
                If IsDate(MydateInicial) Then
                    MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                    Cancelado = 0
                        
                    If IsDate(MyDateFinal) Then
                        MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                        Cancelado = 0
                        
                    ElseIf MyDateFinal = "" Then
                        Cancelado = 2
                        
                    Else
                        MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                        Cancelado = 1
                    End If
                    
                ElseIf MydateInicial = "" Then
                    Cancelado = 2
                    
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            Loop Until Cancelado = 0 Or Cancelado = 2
                
            If Cancelado = 2 Then
                MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
            Else
                    
                MuestraMensaje
                'llama la pantalla del Espera para abrir el reporte
                NameReport = "IProgAlmacen"
                CondicionReport = "[A.FecPlaneada] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                    
                Muestra = MyReport(NameReport, CondicionReport)
                    
                OcultaMensaje
                    
            End If
                
    End Select
    
End Sub

Sub ExplosionArchivos()
    Dim PROGRAMA As String
    Dim existe As Integer
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    If MsgBox("Antes de ejecutar este proceso debes asignar" & vbCrLf & _
            "la ruta X modelo y asignar un nombre de programa." & vbCrLf & vbCrLf & _
            "        ¿Deseas Continuar?", vbYesNo + vbInformation, "Uniformes ALtima") = vbYes Then
            
            
        PROGRAMA = UCase(InputBox("Introduce el programa que deseas explosionar", "¡Uniformes Altima!"))
         
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta721 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
        
        existe = 0
        existe = mi_recordset.RecordCount
        
        If existe > 0 Then
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            Dim rst As ADODB.Recordset
            Dim mi_comando As ADODB.Command
            Dim m As Integer, i As Integer, registro As Integer, limiteprograma As Integer
                        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta722 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
            
            While Not mi_recordset.EOF
                'Consulta para saber si el programa es el mismo en todo el pedido
                
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta723 '" & mi_recordset("NoPedido").value & "'", mi_conexion, rst, False, False)
                
                limiteprograma = rst.RecordCount
                    
                rst.Close
                Set rst = Nothing
                
                If limiteprograma >= 2 Then
                    limiteprograma = 2
                    MsgBox "El pedido: " & mi_recordset("NoPedido").value & " tiene programas distintos capturados" & vbCrLf & vbCrLf & _
                    "¡Por favor checa que los modelos del pedido tengan el mismo programa" & vbCrLf & _
                    "en la pantalla de Asignación de Ruta y Programa X Pedido!", vbCritical, "Uniformes ALtima"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    mi_conexion.Close
                    Set mi_conexion = Nothing
                    Exit Sub
                Else
                    limiteprograma = 1
                End If
                
                mi_recordset.MoveNext
            Wend
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If limiteprograma = 2 Then
                MsgBox "La Explosion de Archivos no se llevo acabo." & vbCrLf & vbCrLf & _
                "¡Verifica que los modelos del pedido tengan el mismo programa!"
                limiteprograma = 1
                mi_conexion.Close
                Set mi_conexion = Nothing
                Exit Sub
            End If
            
            Dim MyPedido As String
            
            'Consulta para saber si el programa existe
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta724 '" & PROGRAMA & "'", mi_conexion, mi_recordset, False, False)
            
            Set Label2.DataSource = mi_recordset
            Label2.DataField = "NoPedido"
            Set Label3.DataSource = mi_recordset
            Label3.DataField = "Consec"
            Set Label4.DataSource = mi_recordset
            Label4.DataField = "CveRuta"
            Set Label6.DataSource = mi_recordset
            Label6.DataField = "CvePrenda"
            Set Label18.DataSource = mi_recordset
            Label18.DataField = "Observaciones"
            
            m = mi_recordset.RecordCount
          
            FProceso.Visible = True
            LbProceso.Caption = " Espere un momento por favor."
            LbCaso.Caption = "Realizando Explosión de Archivos..."
            'Entra al procedimiento
            Set_Barra
            
            For i = 1 To m
                'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
                
                If i <= m Then
                    DibujaBarra (i / m)
                End If
                
                MyPedido = Label2
                
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta725 " & Label4, mi_conexion, rst, False, False)
                
                Set Label5.DataSource = rst
                Label5.DataField = "CveProceso"
                
                While Not rst.EOF
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Agregar122 "
                    Query = Query & "'" & Label2 & "',"
                    Query = Query & "" & Label5 & ","
                    Query = Query & "" & Label3 & ","
                    Query = Query & "" & Label6 & ","
                    Query = Query & "'" & Label18 & "'"
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    
                    Set mi_comando = Nothing
                    
                    rst.MoveNext
                Wend
                
                rst.Close
                Set rst = Nothing
                
                mi_recordset.MoveNext
                
                If MyPedido <> Label2 Then
                    
                    'Actualiza el status del pedido
                    
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Actualizar146 "
                    Query = Query & "'R',"
                    Query = Query & "'" & MyPedido & "',"
                    Query = Query & "'P'"
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    
                    Set mi_comando = Nothing
                    
                End If
                
                
            Next
                  
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            FProceso.Visible = False
                
            If registro > 0 Then
                MsgBox "La explosión de archivos se generado  satisfactoriamente", vbInformation, "Uniformes Altima"
            End If
            
        Else
            MsgBox "El programa que introdujiste no existe." & vbCrLf & _
            "¡Revisa que el programa exista en la BD!", vbCritical, "Uniformes Altima"
            existe = 0
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    Else
        existe = 0
    End If

    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Sub GeneraCalendario()

    Dim Año As String, existe As Integer
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    Do
        Año = InputBox("Introduce el año que deseas generar", "¡Uniformes Altima!")
           
        If IsNumeric(Año) Then
            If Len(Año) > 1 Then
                Año = Left$(Año, 4)
                Año = "01/01/" & Año
                Año = Format(Año, "dd/mm/yyyy")
                Año = year(Año)
                
                If Año >= 2000 Then
                 
                    'Consulta para saber si el No. Factura existe
                    
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta726 " & Año, mi_conexion, mi_recordset, False, False)
                    
                    existe = 0
                    existe = mi_recordset.RecordCount
                    
                    If existe > 0 Then
                        MsgBox "El año que escogiste ya se genero anteriormente" & vbCrLf & "¡Revisa el año que deseas generar o cancela!", vbCritical, "Uniformes Altima"
                        existe = 1
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    End If
                    
                Else
                    MsgBox "Debes introducir un año mayor al 2000", vbCritical, "Uniformes Altima"
                    existe = 1
                End If

            Else
                MsgBox "Debes introducir un año valido", vbCritical, "Uniformes ALtima"
                existe = 1
            End If

        Else
            MsgBox "El dato que introdujiste es incorrecto," & vbCrLf & "¡Por favor introduce un año valido!", vbCritical, "Uniformes Altima"
            existe = 1
        End If
        
    Loop Until Trim(Año) = "" Or existe = 0
        
    If Trim(Año) = "" Then
        MsgBox "Se ha cancelado la acción para generar el calendario.", vbExclamation, "Uniformes Altima"
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        Dim m          As Integer, i As Integer, diasemana As Integer, totaldias As Integer, registro As Integer

        Dim Fecha      As Date

        Dim mi_comando As ADODB.Command
        
        'Aparece la Pantalla de Proceso
        
        FProceso.Visible = True
        LbProceso.Caption = " Espere un momento por favor."
        LbCaso.Caption = "Generando Calendario..."
        'Entra al procedimiento
        Set_Barra
        
        For m = 1 To 12
        
            'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
            If m <= 12 Then
                DibujaBarra (m / 12)
            End If
            
            MV1.value = 1 & "/" & m & "/" & Año
           
            totaldias = Day(DateSerial(Año, m + 1, 0))
                
            For i = 1 To totaldias
                    
                On Error GoTo diasinvalidos

                Fecha = i & "/" & m & "/" & Año
                Fecha = Format(Fecha, "dd/mm/yyyy")
                'MV1 = Format(Fecha, "dd/mm/yyyy")
                MV1 = Format(Fecha, "dd/mm/yyyy")
                     
                diasemana = Weekday(MV1)
        
                Select Case diasemana
                    
                    Case 1
                        'Cuando el dia es Domingo
                            
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Domingo',"
                        Query = Query & "'" & Format(MV1.value, "yyyymmdd") & "'"
                            
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                        Set mi_comando = Nothing
                            
                    Case 2
                        'Cuando el dia es Lunes
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Lunes',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                            
                    Case 3
                        'Cuando el dia es Martes
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Martes',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                            
                    Case 4
                        'Cuando el dia es Miercoles
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Miercoles',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                            
                    Case 5
                        'Cuando el dia es Jueves
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Jueves',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                            
                    Case 6
                        'Cuando el dia es Viernes
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Viernes',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                            
                    Case 7
                        'Cuando el dia es Sabado
                        Set mi_comando = New ADODB.Command
                            
                        Query = "Execute Agregar123 "
                        Query = Query & "" & Año & ","
                        Query = Query & "'Sabado',"
                        Query = Query & "'" & MV1.value & "'"
                            
                        With mi_comando
                            .ActiveConnection = mi_conexion
                            .CommandText = Query
                            .CommandType = adCmdText
                            .Execute registro
                        End With
                            
                        Set mi_comando = Nothing
                End Select
    
            Next i
                
diasinvalidos:
        Next m
        
        FProceso.Visible = False
        
        If registro > 0 Then
            MsgBox "Se ha generado el calendario satisfactoriamente", vbInformation, "Uniformes Altima"
        End If
            
    End If
    
    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Sub GeneraProgTrazoyF()

    Dim existe As Integer, i As Integer
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    If MsgBox("¿Esta seguro que desea generar el programa de Trazo y Foleo y Fusión?", vbYesNo + vbInformation, "Uniformes ALtima") = vbYes Then
            
        Dim MydateInicial As String, MyDateFinal As String

        Dim Cancelado     As Integer
        
        Do
            MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
            MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
            
            If IsDate(MydateInicial) Then
                MydateInicial = Format(MydateInicial, "dd/mm/yyyy")
                Cancelado = 0
                
                If IsDate(MyDateFinal) Then
                    MyDateFinal = Format(MyDateFinal, "dd/mm/yyyy")
                    Cancelado = 0
                
                ElseIf MyDateFinal = "" Then
                    Cancelado = 2
                
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If
            
            ElseIf MydateInicial = "" Then
                Cancelado = 2
            
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If

        Loop Until Cancelado = 0 Or Cancelado = 2
        
        If Cancelado = 2 Then
            MsgBox "Se ha cancelado la acción para generar el programa", vbInformation, "Uniformes Altima"
        Else
            
            'Consulta para traer los registros que correspondan al programa de corte con las fechas solicitadas

            'Se especifica la clave de corte
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta727", mi_conexion, mi_recordset, False, False)
            
            Set Label7.DataSource = mi_recordset
            Label7.DataField = "CveProceso"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Se especifica la clave de Trazo
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta728", mi_conexion, mi_recordset, False, False)
            
            Set Label8.DataSource = mi_recordset
            Label8.DataField = "CveProceso"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Se especifica la clave de Fusión y Foleo
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta729", mi_conexion, mi_recordset, False, False)
            
            Set Label9.DataSource = mi_recordset
            Label9.DataField = "CveProceso"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Consulta para traer los registros que correspondan al programa de corte _
             con las fechas solicitadas
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta730 " & Label7 & ",'" & Format(MydateInicial, "yyyymmdd") & "','" & Format(MyDateFinal, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                
            existe = 0
            existe = mi_recordset.RecordCount
            
            Set Label10.DataSource = mi_recordset
            Label10.DataField = "FechaPlaneada"
            
            i = 1

            If existe > 0 Then
                
                While Not mi_recordset.EOF
                    
                    Dim rst        As ADODB.Recordset

                    Dim mi_comando As ADODB.Command

                    Dim FechaPlan  As String

                    Dim registro   As Integer
                               
                    'Aparece la Pantalla de Proceso
                    FProceso.Visible = True
                    LbProceso.Caption = " Espere un momento por favor."
                    LbCaso.Caption = "Generando Programa..."
                    Set_Barra
                                    
                    'Barra de Estado del porcentaje que se & _
                     va recorriendo de acuerdo al guardado

                    If i <= existe Then
                        DibujaBarra (i / existe)
                    End If
                    
                    FechaPlan = Label10
                    FechaPlan = Format(FechaPlan, "dd/mm/yyyy")
                    
                    'Consulta para saber si el programa existe y el Nopedido
                    Set rst = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta731 " & Label7 & ",'" & Format(FechaPlan, "yyyymmdd") & "'", mi_conexion, rst, False, False)
                    
                    Set Label11.DataSource = rst
                    Label11.DataField = "NoPedido"
                    Set Label12.DataSource = rst
                    Label12.DataField = "Consec"
                    Set Label13.DataSource = rst
                    Label13.DataField = "CveProceso"
                    Set Label14.DataSource = rst
                    Label14.DataField = "FecPlaneada"
                    Set Label16.DataSource = rst
                    Label16.DataField = "Comentarios"
                    
                    While Not rst.EOF

                        Dim FechaCorte As String, FechaTrazo As String, FechaFoleo As String
                        
                        FechaCorte = Format(Label14, "DD/MM/YYYY")
                        
                        Select Case Weekday(FechaCorte)

                            Case vbSunday '   1   Domingo

                            Case vbMonday '   2   Lunes

                            Case vbTuesday '  3   Martes

                            Case vbWednesday  '4   Miércoles

                            Case vbThursday ' 5   Jueves

                            Case vbFriday '   6   Viernes

                            Case vbSaturday ' 7   Sábado
                        End Select
                        
                        'Sila fecha es viernes atrasa un dia y aumenta _
                         3 dias para trazo y Foleo y fusion

                        If Format$(FechaCorte, "dddd") = "Viernes" Then
                            
                            FechaTrazo = DateAdd("D", -1, FechaCorte)
                            FechaFoleo = DateAdd("D", 3, FechaCorte)
                            
                            FechaTrazo = Format(FechaTrazo, "dd/mm/yyyy")
                            FechaFoleo = Format(FechaFoleo, "dd/mm/yyyy")
                            
                            'Sila fecha es Sabado atrasa un dia y aumenta _
                             2 dias para trazo y Foleo y fusion
                        ElseIf Format$(FechaCorte, "dddd") = "Sábado" Then
                            
                            FechaTrazo = DateAdd("D", -1, FechaCorte)
                            FechaFoleo = DateAdd("D", 2, FechaCorte)
                            
                            FechaTrazo = Format(FechaTrazo, "dd/mm/yyyy")
                            FechaFoleo = Format(FechaFoleo, "dd/mm/yyyy")
                            
                            'Sila fecha es Domingo atrasa 2 dias y aumenta _
                             1 dias para trazo y Foleo y fusion
                        ElseIf Format$(FechaCorte, "dddd") = "Domingo" Then
                            
                            FechaTrazo = DateAdd("D", -2, FechaCorte)
                            FechaFoleo = DateAdd("D", 1, FechaCorte)
                            
                            FechaTrazo = Format(FechaTrazo, "dd/mm/yyyy")
                            FechaFoleo = Format(FechaFoleo, "dd/mm/yyyy")
                            
                            'Sila fecha es Lunes atrasa 3 dias y aumenta _
                             1 dia para trazo y Foleo y fusion
                        ElseIf Format$(FechaCorte, "dddd") = "Lunes" Then
                            
                            FechaTrazo = DateAdd("D", -3, FechaCorte)
                            FechaFoleo = DateAdd("D", 1, FechaCorte)
                            
                            FechaTrazo = Format(FechaTrazo, "dd/mm/yyyy")
                            FechaFoleo = Format(FechaFoleo, "dd/mm/yyyy")
                            
                        Else
                        
                            FechaTrazo = DateAdd("D", -1, FechaCorte)
                            FechaFoleo = DateAdd("D", 1, FechaCorte)
                            
                            FechaTrazo = Format(FechaTrazo, "dd/mm/yyyy")
                            FechaFoleo = Format(FechaFoleo, "dd/mm/yyyy")
                            
                        End If
                        
                        'Comando que Update un registro de trazo
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar147 "
                        Query = Query & "'" & Label11 & "',"
                        Query = Query & "" & Label12 & ","
                        Query = Query & "" & Label8 & ","
                        Query = Query & "'" & Format(FechaTrazo, "yyyymmdd") & "',"
                        Query = Query & "'" & Label16 & "'"
                            
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                        
                        'Comando que Update un registro de Foleo
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar148 "
                        Query = Query & "'" & Label11 & "',"
                        Query = Query & "" & Label12 & ","
                        Query = Query & "" & Label9 & ","
                        Query = Query & "'" & Format(FechaFoleo, "yyyymmdd") & "',"
                        Query = Query & "'" & Label16 & "'"
                            
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                        
                        rst.MoveNext

                    Wend
                        
                    rst.Close
                    Set rst = Nothing
                            
                    mi_recordset.MoveNext
                    i = i + 1
                    
                Wend
                         
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Al terminar el proceso ocultar el frame
                FProceso.Visible = False
                    
                If registro > 0 Then
                    MsgBox "El proceso Generar Programa Trazo Foleo - Fusión se realizo exitosamente", vbInformation, "Uniformes Altima"
                End If
                    
            Else
                MsgBox "No hay registros para Generar Programa Trazo Foleo - Fusión", vbCritical, "Uniformes Altima"
            End If
          
        End If
        
    End If
    
    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Sub SalidasMaquila()

    Dim existe As Integer, i As Integer
    
    Set mi_conexion = New ADODB.Connection
    
    Call usersesion.conecta(mi_conexion, False)
    
    If MsgBox("¿Esta seguro que desea generar las Salidas a Maquila?", vbYesNo + vbInformation, "Uniformes ALtima") = vbYes Then
            
        Dim MydateInicial As String, MyDateFinal As String

        Dim Cancelado     As Integer

        Dim mi_comando    As ADODB.Command

        Dim FechaPlan     As String

        Dim registro      As Integer
        
        Do
            MydateInicial = InputBox("Ingresa la fecha de foleo en formato DD/MM/AA")
            MyDateFinal = InputBox("Ingresa la fecha de salida a confección en formato DD/MM/AA")
        
            If IsDate(MydateInicial) Then
                MydateInicial = Format(MydateInicial, "dd/mm/yyyy")
                Cancelado = 0
            
                If IsDate(MyDateFinal) Then
                    MyDateFinal = Format(MyDateFinal, "dd/mm/yyyy")
                    Cancelado = 0
            
                ElseIf MyDateFinal = "" Then
                    Cancelado = 2
            
                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If
        
            ElseIf MydateInicial = "" Then
                Cancelado = 2
        
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If
        
        Loop Until Cancelado = 0 Or Cancelado = 2
        
        If Cancelado = 2 Then
            MsgBox "Se ha cancelado la acción para generar las salidas a maquila", vbInformation, "Uniformes Altima"
        Else
            
            'Consulta para traer los registros que correspondan al programa de corte _
             con las fechas solicitadas

            'Se especifica la clave de corte
            'Selecciona todos los registros de TAvances en donde la fecha inical coincida y cveproceso = 3
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta732 '" & Format(MydateInicial, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
            
            existe = 0
            existe = mi_recordset.RecordCount
            
            i = 1

            If existe > 0 Then
                
                While Not mi_recordset.EOF
                               
                    'Aparece la Pantalla de Proceso
                    FProceso.Visible = True
                    LbProceso.Caption = " Espere un momento por favor."
                    LbCaso.Caption = "Generando Programa..."
                    Set_Barra
                                    
                    'Barra de Estado del porcentaje que se & _
                     va recorriendo de acuerdo al guardado

                    If i <= existe Then
                        DibujaBarra (i / existe)
                    End If
                    
                    'Comando que Update un registro
                    Set mi_comando = New ADODB.Command
                    
                    'Actualiza TAvances modificando statusproceso = 'T'
                    
                    Query = "Execute Actualizar149 "
                    Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                    Query = Query & "" & mi_recordset("Consec").value & ","
                    Query = Query & "" & mi_recordset("CveProceso").value & ","
                    Query = Query & "'T'"
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    Set mi_comando = Nothing
                        
                    'Comando que Update un registro
                    Set mi_comando = New ADODB.Command
                    
                    'Actualiza TAvances asignando FecReal, FecPlaneada y Comentarios
                    
                    Query = "Execute Actualizar150 "
                    Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                    Query = Query & "" & mi_recordset("Consec").value & ","
                    Query = Query & "4,"
                    Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                    Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                    Query = Query & "'" & mi_recordset("Comentarios").value & "'"
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    Set mi_comando = Nothing
                    
                    mi_recordset.MoveNext
                    i = i + 1
                    
                Wend
                         
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Al terminar el proceso ocultar el frame
                FProceso.Visible = False
                
                'Se especifica la clave de corte
                'Consulta en TAvances los que tienen estatus <> 'T', Fecha = Inicial y CveProceso = 10
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta733 '" & Format(MydateInicial, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                
                existe = mi_recordset.RecordCount
                
                i = 1

                If existe > 0 Then
                    
                    While Not mi_recordset.EOF
                                   
                        'Aparece la Pantalla de Proceso
                        FProceso.Visible = True
                        LbProceso.Caption = " Espere un momento por favor."
                        LbCaso.Caption = "Generando Programa..."
                        'Entra al procedimiento
                        Set_Barra
                                        
                        'Barra de Estado del porcentaje que se & _
                         va recorriendo de acuerdo al guardado

                        If i <= existe Then
                            DibujaBarra (i / existe)
                        End If
                        
                        'Comando que Update un registro
                        'Asigna Status = 'T' a los que no la tenian y permanece con la CveProceso = 10
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar151 "
                        Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                        Query = Query & "" & mi_recordset("Consec").value & ","
                        Query = Query & "" & mi_recordset("CveProceso").value & ","
                        Query = Query & "'T'"
                    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                        
                        'Comando que Update un registro
                        'Actualiza TAvances
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar152 "
                        Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                        Query = Query & "" & mi_recordset("Consec").value & ","
                        Query = Query & "4,"
                        Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                        Query = Query & "'" & mi_recordset("Comentarios").value & "'"
                    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                            
                        mi_recordset.MoveNext
                        i = i + 1
                        
                    Wend
                             
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Al terminar el proceso ocultar el frame
                    FProceso.Visible = False
                
                End If
                
                MsgBox "El proceso Generar Salidas a Maquila se realizo exitosamente", vbInformation, "Uniformes Altima"
                    
            Else
                
                'Se especifica la clave de corte
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta734 '" & Format(MydateInicial, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                
                existe = mi_recordset.RecordCount
                
                i = 1

                If existe > 0 Then
                    
                    While Not mi_recordset.EOF
                        
                        'Aparece la Pantalla de Proceso
                        FProceso.Visible = True
                        LbProceso.Caption = " Espere un momento por favor."
                        LbCaso.Caption = "Generando Programa..."
                        Set_Barra
                                        
                        'Barra de Estado del porcentaje que se & _
                         va recorriendo de acuerdo al guardado

                        If i <= existe Then
                            DibujaBarra (i / existe)
                        End If
                        
                        'Comando que Update un registro
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar153 "
                        Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                        Query = Query & "" & mi_recordset("Consec").value & ","
                        Query = Query & "" & mi_recordset("CveProceso").value & ","
                        Query = Query & "'T'"
                    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                        
                        'Comando que Update un registro
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute Actualizar154 "
                        Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                        Query = Query & "" & mi_recordset("Consec").value & ","
                        Query = Query & "4,"
                        Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(MyDateFinal, "yyyymmdd") & "',"
                        Query = Query & "'" & mi_recordset("Comentarios").value & "'"
                    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        Set mi_comando = Nothing
                            
                        mi_recordset.MoveNext
                        i = i + 1
                        
                    Wend
                             
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Al terminar el proceso ocultar el frame
                    FProceso.Visible = False
                    
                    MsgBox "El proceso Generar Salidas a Maquila se realizo exitosamente", vbInformation, "Uniformes Altima"
                    
                Else
                    
                    MsgBox "No hay registros para Generar Salidas a Maquila", vbCritical, "Uniformes Altima"
            
                End If
                
            End If

            Call ImprimirDocumento(Me, 27, "'" & Format(MyDateFinal, "yyyymmdd") & "'")
        End If
        
    End If
    
    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Sub EntradasMaquila()

    Dim MydateInicial As String
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    'Consulta para traer los registros que correspondan al programa de corte _
     con las fechas solicitadas

    'Se especifica la clave de corte
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta735", mi_conexion, mi_recordset, False, False)
    
    existe = 0
    existe = mi_recordset.RecordCount
    
    i = 1

    If existe > 0 Then
        
        While Not mi_recordset.EOF
                       
            'Aparece la Pantalla de Proceso
            FProceso.Visible = True
            LbProceso.Caption = " Espere un momento por favor."
            LbCaso.Caption = "Generando Programa..."
            'Entra al procedimiento
            Set_Barra
                            
            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If i <= existe Then
                DibujaBarra (i / existe)
            End If
            
            Dim FechaCalculada As String
            
            Set Label15.DataSource = mi_recordset
            Label15.DataField = "FecRealRec"
            Set Label17.DataSource = mi_recordset
            Label17.DataField = "FechaEntrega"
            
            FechaCalculada = Format(Label15, "DD/MM/YYYY")
            FechaCalculada = DateAdd("d", 3, FechaCalculada) ' Aumenta 3 dias
            
            Select Case Weekday(FechaCalculada)

                Case vbSunday '   1   Domingo

                Case vbMonday '   2   Lunes

                Case vbTuesday '  3   Martes

                Case vbWednesday  '4   Miércoles

                Case vbThursday ' 5   Jueves

                Case vbFriday '   6   Viernes

                Case vbSaturday ' 7   Sábado
            End Select
            
            'Sila fecha es Miercoles aumenta _
             5 dias para fecPlan
            '            If Format$(FechaCalculada, "dddd") = "Miercoles" Then
            '
            '               FechaCalculada = DateAdd("d", 5, FechaCalculada)
            '
            '                If CDate(FechaCalculada) > CDate(Label17) Then
            '                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                Else
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                End If
            '
            '            'Sila fecha es Jueves aumenta _
            '            5 dias para fecPlan
            '            ElseIf Format$(FechaCalculada, "dddd") = "Jueves" Then
            '
            '               FechaCalculada = DateAdd("d", 5, FechaCalculada)
            '
            '               If CDate(FechaCalculada) > CDate(Label17) Then
            '                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                Else
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                End If
            '
            '            'Sila fecha es viernes  aumenta _
            '            5 dias para fecPlan
            '            ElseIf Format$(FechaCalculada, "dddd") = "Viernes" Then
            '
            '                FechaCalculada = DateAdd("d", 5, FechaCalculada)
            '
            '                If CDate(FechaCalculada) > CDate(Label17) Then
            '                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                Else
            '                    FechaCalculada = Format(FechaCalculada, "MM/DD/YYYY")
            '                End If
                
            'Sila fecha es Sabado aumenta _
             4 dias para fecPlan

            If Format$(FechaCalculada, "dddd") = "Sábado" Then
                
                FechaCalculada = DateAdd("d", 2, FechaCalculada)
                
                If CDate(FechaCalculada) > CDate(Label17) Then
                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                Else
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                End If
              
                'Sila fecha es Domingo aumenta _
                 3 dias para fecPlan
            ElseIf Format$(FechaCalculada, "dddd") = "Domingo" Then
                
                FechaCalculada = DateAdd("d", 1, FechaCalculada)
               
                If CDate(FechaCalculada) > CDate(Label17) Then
                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                Else
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                End If
               
            Else
            
                If CDate(FechaCalculada) > CDate(Label17) Then
                    FechaCalculada = Format(Label17, "DD/MM/YYYY")
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                Else
                    FechaCalculada = Format(FechaCalculada, "dd/mm/yyyy")
                End If
                
            End If
            
            'Comando que Update el statusproceso de confeccion
            Set mi_comando = New ADODB.Command
            
            'ist201009
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = "Update TAvances" & _
            '            " SET StatusProceso='T'" & _
            '            " WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'" & _
            '            " AND Consec=" & mi_recordset("Consec").Value & "" & _
            '            " AND CveProceso=" & mi_recordset("CveProceso").Value & ""
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            Query = "Execute Actualizar155 "
            Query = Query & "'" & mi_recordset("NoPedido").value & "',"
            Query = Query & "" & mi_recordset("Consec").value & ","
            Query = Query & "" & mi_recordset("CveProceso").value & ","
            Query = Query & "'T'"
                    
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Set mi_comando = Nothing
            
            'Comando que Update Fecha plan de PT
            Set mi_comando = New ADODB.Command
            
            'ist201009
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = "Update TAvances" & _
            '            " SET FecPlanRec=#" & FechaCalculada & "#" & _
            '            ", Comentarios='" & mi_recordset("Comentarios").Value & "'" & _
            '            " WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'" & _
            '            " AND Consec=" & mi_recordset("Consec").Value & "" & _
            '            " AND CveProceso=5"
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            Query = "Execute Actualizar156 "
            Query = Query & "'" & mi_recordset("NoPedido").value & "',"
            Query = Query & "" & mi_recordset("Consec").value & ","
            Query = Query & "5,"
            Query = Query & "'" & Format(FechaCalculada, "yyyymmdd") & "',"
            Query = Query & "'" & mi_recordset("Comentarios").value & "'"
                    
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Set mi_comando = Nothing
            
            mi_recordset.MoveNext
            i = i + 1
            
        Wend
                 
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Al terminar el proceso ocultar el frame
        FProceso.Visible = False
                
        'End If
        
        MsgBox "El proceso Generar Entradas de Maquila se realizo exitosamente", vbInformation, "Uniformes Altima"
            
    Else

        MsgBox "No hay registros para Generar Entradas de Maquila", vbCritical, "Uniformes Altima"

    End If

    '
    '        End If
    
    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Sub LiberacionPedidos()

    Dim PedidosLiberados As String

    Dim TotalLiberados   As Integer

    Dim existe           As Integer, i As Integer
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
     
    PedidosLiberados = ""
    TotalLiberados = 0
    
    'MsgBox "Iniciará el proceso de liberación de pedidos completos", Box_Exclamacion, "Líberación de pedidos completos"
            
    Set oDatosAutorizacion = New cDatosAutorizacion
            
    'Solicita la clave de autorización, para proceder a eliminar la información
    
    Load frmAutorizacionGerente
    frmAutorizacionGerente.Show vbModal

    If oDatosAutorizacion.Autorizacion Then
        'Consulta para traer los registros en donde el status del pedido sea <> T
     
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta736", mi_conexion, mi_recordset, False, False)
     
        existe = mi_recordset.RecordCount
     
        'Aparece la Pantalla de Proceso
     
        FProceso.Visible = True
        LbProceso.Caption = " Espere un momento por favor."
        LbCaso.Caption = "Liberando pedidos completos..."
     
        'Entra al procedimiento
        Set_Barra
                                     
        i = 1

        While Not mi_recordset.EOF
     
            'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
         
            If i <= existe Then
                DibujaBarra (i / existe)
            End If
    
            'Ahora buscamos si hay registros relacionados de cada uno de los pedidos con la tabla de TAvances
         
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta737 '" & mi_recordset("NoPedido").value & "'", mi_conexion, rst, False, False)
         
            If Not rst.EOF Then
                rst.Close
                Set rst = Nothing
                 
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta738 '" & mi_recordset("NoPedido").value & "'", mi_conexion, rst, False, False)
             
                If Not rst.EOF Then
             
                    If rst.RecordCount = 1 Then
                     
                        If Trim(rst("Status").value) = "T" Then
                     
                            Set mi_comando = New ADODB.Command
                         
                            Query = "Execute Actualizar157 "
                            Query = Query & "'" & mi_recordset("NoPedido").value & "',"
                            Query = Query & "'T'"
                     
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                         
                            If PedidosLiberados = "" Then
                                PedidosLiberados = mi_recordset("NoPedido").value
                                TotalLiberados = TotalLiberados + 1
                            Else
                         
                                PedidosLiberados = PedidosLiberados & "/ " & mi_recordset("NoPedido").value
                                TotalLiberados = TotalLiberados + 1
                            End If
                        End If
                     
                    End If
             
                End If
             
                rst.Close
                Set rst = Nothing
             
            Else
                rst.Close
                Set rst = Nothing
         
            End If
         
            i = i + 1
            mi_recordset.MoveNext

        Wend
    
        MsgBox "Total de Pedidos Liberados: " & TotalLiberados & vbCrLf & vbCrLf & "Id Pedido(s): " & PedidosLiberados, vbInformation, "Uniformes Altima"
    
        'Aparece la Pantalla de Proceso
        FProceso.Visible = False
    
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
     
    mi_conexion.Close
    Set mi_conexion = Nothing
End Sub

Sub CambiaNoPedido()

    Dim PedidoOrigen   As String

    Dim PedidoCambiado As String
    
    PedidoOrigen = UCase(InputBox("Ingresa  el No. de Pedido que Original", Space(22) & "¡Uniformes Altima ! "))
    PedidoCambiado = UCase(InputBox("Ingresa  el No. de Pedido Nuevo ", Space(22) & "¡Uniformes Altima ! "))
                        
    If Trim(PedidoOrigen) = "" Or Trim(PedidoCambiado) = "" Then
        MsgBox "No puede introducir valores vacios, vuelva a ejecutar el proceso", Box_Exclamacion, "Cambio de No. de pedido"
    Else
        
        Set mi_conexion = New ADODB.Connection
        Call usersesion.conecta(mi_conexion, False)
        
        If Not CierreProd(PedidoOrigen, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
            If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
            
                'Consulta para saber si el pedido a cambiar existe
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta739 '" & PedidoCambiado & "'", mi_conexion, mi_recordset, False, False)
    
                If Not mi_recordset.EOF Then
                    MsgBox "El No. pedido " & PedidoCambiado & " ya existe, por favor cambia el No. pedido", Box_Exclamacion, "Cambio de No. de pedido"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                Else
                    
                    'Actualiza el número de pedido en las tablas TCierrePed, TCierresPedExp, TPersonalXCan,
                    'TPersonal, TConcentrados, TPedidosFac, TPedXMod, TPedidos
                        
                    Query = "Execute ActualizarNoPedido "
                    Query = Query & "'" & PedidoOrigen & "',"
                    Query = Query & "'" & PedidoCambiado & "'"
                        
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    If registro > 0 Then
                        MsgBox "Se ha cambiado el No. de pedido " & PedidoOrigen & " por el nuevo No. pedido " & PedidoCambiado, Box_Informacion, "Cambio de No. de pedido"
                    End If
                    
                End If

            Else
                MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", Box_Error, "Cambio de No. de pedido"
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", Box_Error, "Cambio de No. de pedido"
        End If
            
        mi_conexion.Close
        Set mi_conexion = Nothing
    
    End If
    
End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de Porcentaje

    Dim strPorcentaje As String

    If Porcentaje < 0 Or Porcentaje > 100 Then

        Exit Sub

    End If

    strPorcentaje = Format(Porcentaje, "#0 %")
    lblBarra.Width = Porcentaje * lblfondo.Width

    DoEvents
    lblPercentUp.Caption = strPorcentaje

    DoEvents
    lblPercentDown.Caption = strPorcentaje

    DoEvents
End Sub

Private Sub Set_Barra()

    'Procedimiento que va llenando las barras
    With lblPercentDown
        .Top = 0
        .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
        .ForeColor = lblBarra.BackColor
        .Height = lblfondo.Height
    End With
    
    With lblPercentUp
        .Top = lblPercentDown.Top
        .Left = lblPercentDown.Left
        .Height = lblPercentDown.Height
        .Width = lblPercentDown.Width
        .ForeColor = lblfondo.BackColor
    End With

    With lblBarra
        .Top = lblfondo.Top
        .Left = lblfondo.Left
        .Width = 0
        .Height = lblfondo.Height
        .ZOrder 0
    End With

    DibujaBarra 0
End Sub

Private Sub MnuSalidasMaqTOP_Click()

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Do
        MydateInicial = InputBox("Ingresa la fecha Real de Confección Inicial en formato DD/MM/AA")
        MyDateFinal = InputBox("Ingresa la fecha Real de Confección Final en formato DD/MM/AA")
        
        If IsDate(MydateInicial) Then
            MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
            Cancelado = 0
            
            If IsDate(MyDateFinal) Then
                MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                Cancelado = 0
            
            ElseIf MyDateFinal = "" Then
                Cancelado = 2
            
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If
        
        ElseIf MydateInicial = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
            Cancelado = 1
        End If
        
    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver las salidas a maquila", vbInformation, "Uniformes Altima"
    Else
        
        MuestraMensaje
        'llama la pantalla del Espera para abrir el reporte
        NameReport = "ISalidasMaq"
        CondicionReport = "[A.FecReal] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
        
        Muestra = MyReport(NameReport, CondicionReport)
        
        OcultaMensaje
                    
    End If

End Sub

Private Sub mnuRC_Click(Index As Integer)

    Dim NumeroCliente As String, MyPrenda As String

    Dim preciolocal   As Integer, precioforaneo As Integer, Especial As Integer

    Dim precionuevo   As Integer, precioanterior As Integer, TPol As Integer, TPlano As Integer

    Dim fBCotizacion  As Busqueda
    
    'Abre los reportes de Contabilidad
    Select Case Index
     
        Case 0

            If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                'Ingresa el No de Pedido para el reporte
                NumeroCliente = InputBox("Ingresa  el No. de el Cliente", Space(22) & "¡Uniformes Altima ! ")
                                    
                If Trim(NumeroCliente) = "" Then
                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                Else
                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IClientesFS"
                    CondicionReport = "[TClientes.NumCliente]= " & NumeroCliente & ""
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
        
                End If
    
            End If
        
    End Select

End Sub

Private Sub MnuRCotiza_Click(Index As Integer)
    
End Sub

Private Sub MnuRCD_Click(Index As Integer)
               
End Sub

Private Sub MnuRCMail_Click(Index As Integer)
    
End Sub

Private Sub MnuRCDMail_Click(Index As Integer)
    
End Sub

Private Sub MnuSalirTOP_Click()
        
    '    If MsgBox("¿Esta seguro que desea Salir de la aplicación?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    Set mi_recordset = Nothing
    Set mi_conexion = Nothing
    Unload Me
    '    End If
End Sub

Private Sub MnuVentasA_Click(Index As Integer)
    
    vCtlTipoAyudaVisual = "Ventas"
    frmImprimirAyudaVisual.Show 1
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        
        'ist201009
        '        ConsultaCriterio = "SELECT NoPedido" & _
        '              " FROM TPedidosFac" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta742 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Abre el Reporte las Ayudas Visuales
            Select Case Index
            
                Case 0
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas Seleccionadas"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
            
                Case 1
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 1"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                            
                Case 2
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 2"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                    
                Case 3
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 3"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                        
                Case 4
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 4"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                        
                Case 5
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 5"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                        
                Case 6
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 6"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
            
                Case 7
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 7"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                        
                Case 8
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 8"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
            
                Case 9
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 9"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                        
                Case 10
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IModelos y Telas 10"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                            
            End Select
            
        End If
    End If
            
End Sub

Private Sub MnuSolicitudSastres_Click()
    vMenuSolicitudSastre = "Ventas"
    Load LstSolicitudSastre
    LstSolicitudSastre.Show vbModal
End Sub

Private Sub MnuVentasATop_Click()
    vCtlTipoAyudaVisual = "Ventas"
    frmImprimirAyudaVisual.Show 1
End Sub

Private Sub Ger01_Click()
    frmImprimirResumenVentas.Show
End Sub

Private Sub MnuVentasCar_Click()
frmImprimirCartaComposturas.Impr = False

    frmImprimirCartaComposturas.Show
End Sub

Private Sub MnuVentasCarC_Click()
frmImprimirCartaComposturas.Impr = True

    frmImprimirCartaComposturas.Show
End Sub

Private Sub MnuVentasG_Click(Index As Integer)
    frmImprimirResumenVentas.Show
End Sub

Private Sub MnuVentasRE_Click(Index As Integer)

    '    'Ingresa el No de Pedido para el reporte
    '    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
    '
    '    If Trim(MyPedido) = "" Then
    '        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    '    Else
    '
    '        'Establece la conexion con la bd
    '        Call usersesion.conecta(mi_conexion, Error)
    '
    '        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & _
    '        "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
    '
    '
    '        'Consulta para traer los datos de acuerdo al No de Pedido
    ''ist201009
    ''        ConsultaCriterio = "SELECT NoPedido" & _
    ''              " FROM TPedidosFac" & _
    ''              " WHERE NoPedido='" & MyPedido & "'"
    '
    '        Error = False
    ''        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    '
    '        Call usersesion.Consulta("Execute Consulta743 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
    '
    '        If Error = True Then
    '
    '            Call MyError.MensajeError
    '
    '            Exit Sub
    '        End If
    '
    '        'Si no hay datos
    '        If mi_recordset.BOF Then
    '            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & _
    '            "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
    '            mi_recordset.Close
    '            Set mi_recordset = Nothing
    '            Exit Sub
    '        Else
    '            mi_recordset.Close
    '            Set mi_recordset = Nothing
    '
    '            'Abre el reporte del pedido General
    '            Select Case Index
    '
    '                Case 0
    '
    '                    MuestraMensaje
    '                    'llama la pantalla del Espera para abrir el reporte
    '                    NameReport = "IPedG"
    '                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
    '
    '                    Muestra = MyReport(NameReport, CondicionReport)
    '
    '                    OcultaMensaje
    '
    '            End Select
    '
    '        End If
    '    End If

    frmImprimirPedido.Show vbModal
End Sub

Private Sub MnuVentasReportesCat_Click(Index As Integer)

    Dim NumeroCliente As String

    'Abre los reportes de los Catalogos
    Select Case Index
        
        Case 0
               
            Call ImprimirDocumento(Me, 54)
            
        Case 1
            
            Call ImprimirDocumento(Me, 55)
        
        Case 2

            frmImprimirCliente.Show vbModal

        Case 3

            frmImprimirRegistroAltaClientes.Show vbModal
            
        Case 4 'Familias de Géneros
            ImprimirDocumento Me, 17

        Case 5 'Familias de Prendas
            ImprimirDocumento Me, 15

        Case 6 'Familias de Composiciones
            ImprimirDocumento Me, 16

        Case 7 'Precios de ventas
            frmImprimirListaPrecios.Show vbModal

        Case 8 'Clientes por Agente
            frmImprimirClientesxAgente.Show vbModal

    End Select
    
End Sub

Private Sub MueEntTotal_Click(Index As Integer)
 PedidosEntregadosTD.Show vbModal
End Sub

Private Sub PrenMaq_Click(Index As Integer)
Select Case Index
Case 0 'Por fecha planeada

Prendasxrecibir.Show

Case 1 'Por fecha de entrega
PrendasxrecibirEntrega.Show


End Select
End Sub

'Private Sub MnuVentasReportesPV_Click(Index As Integer)
'    Dim prendainicial As String
'    Dim prendafinal As String
'
'    'Abre los reportes y catalogos de la bd
'    Select Case Index
'
'        Case 0
'            If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'
'                MuestraMensaje
'                'llama la pantalla del Espera para abrir el reporte
'                NameReport = "IPreciosPrendas"
'                CondicionReport = ""
'
'                Muestra = MyReport(NameReport, CondicionReport)
'
'                OcultaMensaje
'
'            End If
'
'        Case 1
'            If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'
'                'Ingresa el No de Prenda para el reporte
'                prendainicial = InputBox("Ingresa  el No. de Modelo inicial", Space(22) & "¡Uniformes Altima ! ")
'                prendafinal = InputBox("Ingresa  el No. de Modelo final", Space(22) & "¡Uniformes Altima ! ")
'
'                If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
'                    MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
'                Else
'
'                    MuestraMensaje
'                    'llama la pantalla del Espera para abrir el reporte
'                    NameReport = "IPreciosPrendasXModelo"
'                    CondicionReport = "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
'
'                    Muestra = MyReport(NameReport, CondicionReport)
'
'                    OcultaMensaje
'
'                End If
'
'            End If
'
'    End Select
'End Sub

Private Sub REConE_Click(Index As Integer)
        
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta744 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            'Abre los reportes del Concentrado Especial
            Select Case Index
                
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                        
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                            
                Case 2
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoE70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
        
            End Select

        End If
    End If

End Sub

Private Sub REConERS_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta745 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Especial X R. Social
            Select Case Index
            
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXRZM30"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                            
                        Muestra = MyReport(NameReport, CondicionReport)
                            
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                
                    If TColumn < 43 Then
                           
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXRZM42"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                                        
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoEXRZM70"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
            
            End Select

        End If
    End If

End Sub

Private Sub REConERSM_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta746 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes X Montos del Concentrado Especial X R. Social
            Select Case Index
            
                Case 0
                        
                    'Ingresa el No de Pedido para el reporte
                    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                            
                    If Trim(MyPedido) = "" Then
                        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                    Else
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXRZM$30"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                            
                        Muestra = MyReport(NameReport, CondicionReport)
                            
                        OcultaMensaje
                            
                    End If
                
                Case 1
                        
                    'Ingresa el No de Pedido para el reporte
                    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                                            
                    If Trim(MyPedido) = "" Then
                        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
                    Else
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXRZM$42"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                            
                        Muestra = MyReport(NameReport, CondicionReport)
                            
                        OcultaMensaje
                            
                    End If
                    
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoEXRZM$70"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                            
                    Muestra = MyReport(NameReport, CondicionReport)
                            
                    OcultaMensaje
            
            End Select

        End If
    End If

End Sub

Private Sub REConES_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta747 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Especial X Sucursal
            Select Case Index
            
                Case 0
                    
                    If TColumn < 31 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXSM30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXSM42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 2
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoEXSM70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                            
            End Select

        End If
    End If

End Sub

Private Sub REConESM_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta748 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes X Montos del Concentrado Especial X Sucursal
            Select Case Index
            
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXSM$30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoEXSM$42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                            
                        Muestra = MyReport(NameReport, CondicionReport)
                            
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                
                Case 2
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoEXSM$70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                            
            End Select

        End If
    End If

End Sub

Private Sub REConEXM_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta749 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Especial X Montos
            Select Case Index
                
                Case 0
                
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE$30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                                                    
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoE$42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 2
                                                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoE$70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                
            End Select

        End If
    End If

End Sub

Private Sub REConG_Click(Index As Integer)
        
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta750 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Abre los reportes del Concentrado Union o General
            Select Case Index
            
                Case 0
                        
                    If TColumn < 31 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoU30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                                        
                Case 1
                                                        
                    If TColumn < 43 Then
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoU42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                        
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                                                
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoU70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                       
            End Select

        End If
    End If

End Sub

Private Sub REConGRS_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta751 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Union o General X R. Social
            Select Case Index
            
                Case 0
                        
                    If TColumn < 31 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoUXRZM30"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                            
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                    
                Case 1
                        
                    If TColumn < 43 Then
                    
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoUXRZM42"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                    
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoUXRZM70"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                
            End Select

        End If
    End If
    
End Sub

Private Sub REConGS_Click(Index As Integer)
        
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta752 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Union o General X Sucursal
            Select Case Index
            
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoUXSM30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                         
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                
                Case 1
                        
                    If TColumn < 43 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoUXSM42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                        
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                            
                Case 2
                    
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoUXSM70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                    
            End Select

        End If
    End If

End Sub

Private Sub REConN_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta753 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Normal
            Select Case Index
            
                Case 0
                    
                    If TColumn < 31 Then
                    
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoN30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 1
                    
                    If TColumn < 43 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoN42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
            
                Case 2
                        
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoN70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
            
            End Select

        End If
    End If
            
End Sub

Private Sub REConNRS_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta754 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Normal X R. Social
            Select Case Index
                
                Case 0
                    
                    If TColumn < 31 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoNXRZM30"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                    
                Case 1
                        
                    If TColumn < 43 Then
                            
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoNXRZM42"
                        CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                    
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoNXRZM70"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
        
            End Select

        End If
    End If

End Sub

Private Sub REConNS_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist20109
        '        ConsultaCriterio = "SELECT Count(Consec) As TotalColumnas" & _
        '              " FROM TPedXMod" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta755 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
    
            TColumn = mi_recordset("TotalColumnas").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del Concentrado Normal X Sucursal
            Select Case Index
            
                Case 0
                
                    If TColumn < 31 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoNXSM30"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    Else
                        
                        MsgBox "El reporte sobrepasa los 30 modelos permitidos, por favor saca el reporte de 42 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                            
                Case 1
                
                    If TColumn < 43 Then
                        
                        MuestraMensaje
                        'llama la pantalla del Espera para abrir el reporte
                        NameReport = "ICoNXSM42"
                        CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                        
                        Muestra = MyReport(NameReport, CondicionReport)
                        
                        OcultaMensaje
                    Else
                        
                        MsgBox "El reporte sobrepasa los 42 modelos permitidos, por favor saca el reporte de 70 Modelos", vbCritical, "Uniformes Altima"
                        
                    End If
                    
                Case 2
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "ICoNXSM70"
                    CondicionReport = "[TPedidos.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                                
            End Select

        End If
    End If

End Sub

Private Sub RepCargaDi_Click(Index As Integer)
Select Case Index

Case 0
frmCargaDiMens.Show vbModal

Case 1

  frmImprimirControlMueXPedDi.Show vbModal

End Select
End Sub


Private Sub REPRS_Click(Index As Integer)

    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT NoPedido" & _
        '              " FROM TPedidosFac" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta756 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Abre los reportes X R. Social y Genral X R. Social
            Select Case Index
            
                Case 0
                        
                    MuestraMensaje
                    
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXRZG"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"

                    Muestra = MyReport(NameReport, CondicionReport)

                    OcultaMensaje
            
                Case 1
                            
                    MuestraMensaje
                    
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXRZ"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                                        
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                    
                    Case 2
                         MuestraMensaje
                    
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXRZ"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                                        
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                    
            
            End Select

        End If
    End If

End Sub

Private Sub REPxS_Click(Index As Integer)
    
    'Ingresa el No de Pedido para el reporte
    MyPedido = InputBox("Ingresa  el No. de Pedido", Space(22) & "¡Uniformes Altima ! ")
                        
    If Trim(MyPedido) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
        
        'Establece la conexion con la bd
        Call usersesion.conecta(mi_conexion, Error)
        
        If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Intenta mas tarde!", vbCritical, "Uniformes Altima": Exit Sub
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        'ist201009
        '        ConsultaCriterio = "SELECT NoPedido" & _
        '              " FROM TPedidosFac" & _
        '              " WHERE NoPedido='" & MyPedido & "'"
                    
        Error = False
        '        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        Call usersesion.Consulta("Execute Consulta757 '" & MyPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        If Error = True Then
            
            Call MyError.MensajeError
            
            Exit Sub

        End If
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No se ha realizado el proceso de Totales X R. Social de este Pedido: " & MyPedido & ", " & vbCrLf & vbCrLf & "¡Por favor realize este proceso antes de ver el reporte! ", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing

            Exit Sub

        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            'Abre los reportes del pedido X sucursal, Normal, Especial y General
            Select Case Index
            
                Case 0
                
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXSG"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                                                  
                Case 1
                            
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXSN"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                    
                    OcultaMensaje
                
                Case 2
                                                   
                    MuestraMensaje
                    'llama la pantalla del Espera para abrir el reporte
                    NameReport = "IPedXSA"
                    CondicionReport = "[P.NoPedido]= '" & MyPedido & "'"
                    
                    Muestra = MyReport(NameReport, CondicionReport)
                            
                    OcultaMensaje
            
            End Select

        End If
    End If

End Sub


Private Sub ResumenCTOP_Click()

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Do
        MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
        MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
        
        If IsDate(MydateInicial) Then
            MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
            Cancelado = 0
            
            If IsDate(MyDateFinal) Then
                MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                Cancelado = 0
            
            ElseIf MyDateFinal = "" Then
                Cancelado = 2
            
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If
        
        ElseIf MydateInicial = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        MuestraMensaje
        'llama la pantalla del Espera para abrir el reporte
        NameReport = "IResumenProdF2"
        CondicionReport = "[A.FecReal] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
        
        Muestra = MyReportArgs(NameReport, CondicionReport)
        
        OcultaMensaje
        
    End If
End Sub

Private Sub ResumenFTOP_Click()

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Do
        MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
        MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
        
        If IsDate(MydateInicial) Then
            MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
            Cancelado = 0
            
            If IsDate(MyDateFinal) Then
                MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                Cancelado = 0
            
            ElseIf MyDateFinal = "" Then
                Cancelado = 2
            
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If
        
        ElseIf MydateInicial = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        MuestraMensaje
        'llama la pantalla del Espera para abrir el reporte
        NameReport = "IResumenProdF"
        CondicionReport = "[A.FecPlanRec] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
        
        Muestra = MyReportArgs(NameReport, CondicionReport)
        
        OcultaMensaje
        
    End If
         
End Sub

Private Sub ResumenPTOP_Click()

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Do
        MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
        MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")
        
        If IsDate(MydateInicial) Then
            MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
            Cancelado = 0
            
            If IsDate(MyDateFinal) Then
                MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                Cancelado = 0
            
            ElseIf MyDateFinal = "" Then
                Cancelado = 2
            
            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If
        
        ElseIf MydateInicial = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        MuestraMensaje
        'llama la pantalla del Espera para abrir el reporte
        NameReport = "IResumenProdP"
        CondicionReport = "[P.FechaEntrega] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
        
        Muestra = MyReportArgs(NameReport, CondicionReport)
        
        OcultaMensaje
        
    End If

End Sub

Private Sub EliminaFactura()

    Dim Documento As String

    Dim Cancelado As Integer

    Dim CadenaDoc As String

    Dim strCadena As String
    
    Do
        Documento = InputBox("Introduce el No. de Factura a Eliminar", "¡Uniformes Altima!")
        
        If IsNumeric(Documento) Then
            Cancelado = 0
        
        ElseIf Documento = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      La Factura debe ser Numerico" & vbCrLf & "¡Por favor verifica que hayas ingresado bien el No Factura!", vbCritical, "Uniformes Altima"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        'Abrir Conexion a la Base de datos
        Set mi_conexion = New ADODB.Connection
        Call usersesion.conecta(mi_conexion, False)
        
        'Consulta para saber si el documento existe
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta758 " & Documento, mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            
            Set Label19.DataSource = mi_recordset
            Label19.DataField = "NoFacturaLiga"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Consulta para saber si el documento existe
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta759 " & Label19, mi_conexion, mi_recordset, False, False)
            
            If Not mi_recordset.EOF Then
                
                CadenaDoc = ""

                While Not mi_recordset.EOF
                    
                    If CadenaDoc = "" Then
                        CadenaDoc = mi_recordset("NoParcialidad").value
                    Else
                        CadenaDoc = CadenaDoc & ", " & mi_recordset("NoParcialidad").value
                    End If
                    
                    mi_recordset.MoveNext

                Wend
                
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                MsgBox " No es posible eliminar la factura porque contiene " & vbCrLf & "las siguientes parcialidades ligadas(" & CadenaDoc & ")" & vbCrLf & "Elimine primero las parcialidades ligadas a la factura.", vbCritical, "Uniformes Altima"
                
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Consulta para saber si el documento existe
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta760 " & Label19, mi_conexion, mi_recordset, False, False)
                
                If Not mi_recordset.EOF Then
                    
                    CadenaDoc = ""

                    While Not mi_recordset.EOF
                        
                        If CadenaDoc = "" Then
                            CadenaDoc = mi_recordset("NoDocumento").value
                        Else
                            CadenaDoc = CadenaDoc & ", " & mi_recordset("NoDocumento").value
                        End If
                        
                        mi_recordset.MoveNext

                    Wend
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    MsgBox " No es posible eliminar la factura porque contiene " & vbCrLf & "las siguientes Notas de Crédito ligadas(" & CadenaDoc & ")" & vbCrLf & "Elimine primero las Notas de Credito ligadas a la factura.", vbCritical, "Uniformes Altima"
                    
                Else
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Consulta para saber si el documento existe
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta761 " & Label19, mi_conexion, mi_recordset, False, False)
                    
                    strCadena = ""

                    If Not mi_recordset.EOF Then
                        strCadena = "Factura;" & mi_recordset("NoDocumento").value & ";" & mi_recordset("NoPedido").value & ";" & mi_recordset("NoFacturaLiga").value & ";" & mi_recordset("FechaFactura").value & ";" & mi_recordset("NumCliente").value & ";" & mi_recordset("NoRazonSocial").value & ";" & mi_recordset("TotalFac").value & ";" & mi_recordset("ObservacionesFac").value & ";" & mi_recordset("Status").value & ";" & mi_recordset("Comentarios").value & ";" & Now & ";"
                                    
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Se eliminan los registros de detalle
                    
                    Query = "Execute Eliminar115 " & Documento
                    Set mi_comando = New ADODB.Command
                    registro = 0
                    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    'Se elimina la Factura
                    
                    Query = "Execute Eliminar116 " & Documento
                    Set mi_comando = New ADODB.Command
                    registro = 0
                    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    If registro > 0 Then
                        abreArchivo (strCadena)
                        MsgBox "La factura se Elimino Correctamente", vbInformation, "Uniformes Altima"
                    Else
                        MsgBox "No se Pudo eliminar la Factura", vbCritical, "Uniformes Altima"
                    End If
                      
                End If
                
            End If
            
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            MsgBox " No es posible eliminar la factura porque su Status es Impreso", vbCritical, "Uniformes Altima"
            
        End If
              
        mi_conexion.Close
        Set mi_conexion = Nothing
        
    End If
      
End Sub

Private Sub EliminaParcialidad()

    Dim Documento As String

    Dim Cancelado As Integer

    Dim strCadena As String

    Do
        Documento = InputBox("Introduce el No. de Parcialidad a Eliminar", "¡Uniformes Altima!")
        
        If IsNumeric(Documento) Then
            Cancelado = 0
        
        ElseIf Documento = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      La parcialidad debe ser numerico" & vbCrLf & "¡Por favor verifica que hayas ingresado bien el No. Parcialidad!", vbCritical, "Uniformes Altima"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        'Abrir Conexion a la Base de datos
        Set mi_conexion = New ADODB.Connection
        Call usersesion.conecta(mi_conexion, False)
        
        'Consulta para saber si el documento existe
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta762 " & Documento, mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            
            Set Label20.DataSource = mi_recordset
            Label20.DataField = "NoFacturaLiga"
            Set Label21.DataSource = mi_recordset
            Label21.DataField = "Status"
            Set Label22.DataSource = mi_recordset
            Label22.DataField = "NoPago"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label21 = "Impreso" Or Label21 = "Cancelado" Then
                
                MsgBox "El Status de la parcialidad No. " & Documento & " es Impreso o esta Cancelado," & vbCrLf & "No se puede eliminar la parcialidad", vbCritical, "Uniformes Altima"
                
            Else
            
                'Consulta para saber si el documento existe
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta763 " & Label20, mi_conexion, mi_recordset, False, False)
                
                If Not mi_recordset.EOF Then
                    
                    'Si la parcialidad que se va a Eliminar es la ultima que se capturo
                    
                    If Label22 = mi_recordset("PAGO").value Then
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        'Consulta para saber si el documento existe
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta764 " & Documento, mi_conexion, mi_recordset, False, False)
                        
                        strCadena = ""

                        If Not mi_recordset.EOF Then
                            strCadena = "Parcialidad;" & mi_recordset("NoParcialidad").value & ";" & mi_recordset("NoPedido").value & ";" & mi_recordset("NoFacturaLiga").value & ";" & mi_recordset("FechaParcialidad").value & ";" & mi_recordset("NoPago").value & ";" & mi_recordset("TotalParcialidad").value & ";" & mi_recordset("ObservacionesParcial").value & ";" & mi_recordset("Status").value & ";" & mi_recordset("Comentarios").value & ";" & Now & ";"
                                        
                        End If
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        Query = "Execute Eliminar117 " & Documento
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'Pone en cero el numero de pago en la tabla TTotParcialidades
                        
                        If Label22 = 1 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar128 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 2 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar129 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 3 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar130 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 4 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar131 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 5 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar132 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        End If
                        
                        If registro > 0 Then
                            abreArchivo (strCadena)
                            MsgBox " La parcialidad " & Documento & " ha sido eliminada satisfacoriamente", vbInformation, "Uniformes Altima"
                            
                        Else
                            
                            MsgBox " Hubo un problema al eliminar la parcialidad " & Documento & "", vbCritical, "Uniformes Altima"
                            
                        End If
                    
                    Else
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        MsgBox "No se puede Eliminar la parcialidad," & vbCrLf & "ya que no es la ultima parcialidad que se introdujo", vbCritical, "Uniformes Altima"
                    
                    End If
                    
                Else
                    MsgBox " Hubo un problema al eliminar la parcialidad " & Documento & "", vbCritical, "Uniformes Altima"
                End If
            
            End If
                
        Else
                
            MsgBox "No existe el No. de Parcialidad que ingreso", vbCritical, "Uniformes Altima"
                
        End If
        
        mi_conexion.Close
        Set mi_conexion = Nothing
        
    End If
    
End Sub

Private Sub EliminaPagos()

    Dim Documento As String

    Dim Cancelado As Integer

    Dim strCadena As String

    Do
        Documento = InputBox("Introduce el Folio del Pago a Eliminar", "¡Uniformes Altima!")
        
        If IsNumeric(Documento) Then
            Cancelado = 0
        
        ElseIf Documento = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      El pago debe ser numerico" & vbCrLf & "¡Por favor verifica que hayas ingresado bien el Folio de Pago!", vbCritical, "Uniformes Altima"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        'Abrir Conexion a la Base de datos
        Set mi_conexion = New ADODB.Connection
        Call usersesion.conecta(mi_conexion, False)
        
        'Consulta para saber si el documento existe
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta801 " & Documento, mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            
            Set Label20.DataSource = mi_recordset
            Label20.DataField = "NoFacturaLiga"
            Set Label21.DataSource = mi_recordset
            Label21.DataField = "Status"
            Set Label22.DataSource = mi_recordset
            Label22.DataField = "NoPago"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label21 = "Impreso" Or Label21 = "Cancelado" Then
                
                MsgBox "El Status del Folio de Pago " & Documento & " es Impreso o esta Cancelado," & vbCrLf & "No se puede eliminar el folio de pago", vbCritical, "Uniformes Altima"
                
            Else
            
                'Consulta para saber si el documento existe
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta802 " & Label20, mi_conexion, mi_recordset, False, False)
                
                If Not mi_recordset.EOF Then
                    
                    'Si el folio de pago que se va a Eliminar es el ultimo que se capturo
                    
                    If Label22 = mi_recordset("PAGO").value Then
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        'Consulta para saber si el documento existe
                        
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta803 " & Documento, mi_conexion, mi_recordset, False, False)
                        
                        strCadena = ""

                        If Not mi_recordset.EOF Then
                            strCadena = "Pago;" & mi_recordset("FolioPago").value & ";" & mi_recordset("NoPedido").value & ";" & mi_recordset("NoFacturaLiga").value & ";" & mi_recordset("FechaPago").value & ";" & mi_recordset("NoPago").value & ";" & mi_recordset("TotalPago").value & ";" & mi_recordset("ObservacionesPago").value & ";" & mi_recordset("Status").value & ";" & mi_recordset("Comentarios").value & ";" & Now & ";"
                                        
                        End If
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        Query = "Execute Eliminar129 " & Documento
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'Pone en cero el numero de pago en la tabla TTotPagos
                        
                        If Label22 = 1 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar169 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 2 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar170 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 3 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar171 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 4 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar172 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Label22 = 5 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar173 "
                            Query = Query & "" & Label20 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        End If
                        
                        If registro > 0 Then
                            abreArchivo (strCadena)
                            MsgBox " El folio de pago " & Documento & " ha sido eliminado satisfacoriamente", vbInformation, "Uniformes Altima"
                            
                        Else
                            
                            MsgBox " Hubo un problema al eliminar el folio de pago " & Documento & "", vbCritical, "Uniformes Altima"
                            
                        End If
                    
                    Else
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        MsgBox "No se puede Eliminar el folio de pago," & vbCrLf & "ya que no es el ultimo folio de pago que se introdujo", vbCritical, "Uniformes Altima"
                    
                    End If
                    
                Else
                    MsgBox " Hubo un problema al eliminar el folio de pago " & Documento & "", vbCritical, "Uniformes Altima"
                End If
            
            End If
                
        Else
                
            MsgBox "No existe el Filio de Pago que ingreso", vbCritical, "Uniformes Altima"
                
        End If
        
        mi_conexion.Close
        Set mi_conexion = Nothing
        
    End If
    
End Sub

Private Sub EliminaNota()

    Dim Documento As String

    Dim Cancelado As Integer

    Dim strCadena As String
    
    Do
        Documento = InputBox("Introduce el No. de Nota de Crédito a Eliminar", "¡Uniformes Altima!")
        
        If IsNumeric(Documento) Then
            Cancelado = 0
        
        ElseIf Documento = "" Then
            Cancelado = 2
        
        Else
            MsgBox "      La Nota de Crédito debe ser numerico" & vbCrLf & "¡Por favor verifica que hayas ingresado bien el No. Nota de Crédito!", vbCritical, "Uniformes Altima"
            Cancelado = 1
        End If

    Loop Until Cancelado = 0 Or Cancelado = 2
    
    If Cancelado = 2 Then
        MsgBox "Se ha cancelado la acción para ver el informe", vbInformation, "Uniformes Altima"
    Else
        
        'Abrir Conexion a la Base de datos
        Set mi_conexion = New ADODB.Connection
        'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
        'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
        'ist201009 mi_conexion.ConnectionString = Cad_Conexion_DB
        'ist201009 mi_conexion.Open
        
        Call usersesion.conecta(mi_conexion, False)
        
        'Consulta para saber si el documento existe
        Set mi_recordset = New ADODB.Recordset

        'ist201009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT Status" & _
        '              " FROM TFacturas" & _
        '              " WHERE NoDocumento=" & Documento & "" & _
        '              " AND CveDoc=10"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta765 " & Documento, mi_conexion, mi_recordset, False, False)
        
        Set Label21.DataSource = mi_recordset
        Label21.DataField = "Status"
            
        If Not mi_recordset.EOF Then
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label21 <> "Impreso" Or Label21 <> "Cancelado" Then
                
                'Consulta para saber si el documento existe
                Set mi_recordset = New ADODB.Recordset
        
                'ist201009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT *" & _
                '                      " FROM TFacturas" & _
                '                      " WHERE NoDocumento=" & Documento & "" & _
                '                      " AND CveDoc=10"
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta766 " & Documento, mi_conexion, mi_recordset, False, False)
                
                strCadena = ""

                If Not mi_recordset.EOF Then
                    strCadena = "Nota Crédito;" & mi_recordset("NoDocumento").value & ";" & mi_recordset("NoPedido").value & ";" & mi_recordset("NoFacturaLiga").value & ";" & mi_recordset("FechaFactura").value & ";" & mi_recordset("NumCliente").value & ";" & mi_recordset("NoRazonSocial").value & ";" & mi_recordset("TotalFac").value & ";" & mi_recordset("ObservacionesFac").value & ";" & mi_recordset("Status").value & ";" & mi_recordset("Comentarios").value & ";" & Now & ";"
                                
                End If
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                    
                'Se eliminan los registros de detalle
                'ist201009
                '                Query = "DELETE FROM TFacturasDetalle WHERE NoDocumento=" & Documento & " AND CveDoc=10"
                
                Query = "Execute Eliminar118 " & Documento
                '                mi_conexion.Execute Query, registro, adCmdText
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                'Se elimina la Nota de credito
                'ist201009
                '                Query = "DELETE FROM TFacturas WHERE NoDocumento=" & Documento & ""
                
                Query = "Execute Eliminar119 " & Documento
                '                mi_conexion.Execute Query, registro, adCmdText
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                If registro > 0 Then
                    abreArchivo (strCadena)
                    MsgBox " La Nota de Crédito " & Documento & " ha sido eliminada satisfacoriamente", vbInformation, "Uniformes Altima"
                    
                Else
                    
                    MsgBox " Hubo un problema al eliminar la Nota de Crédito " & Documento & "", vbCritical, "Uniformes Altima"
                    
                End If
                
            Else
                            
                MsgBox "El Status de la Nota de Crédito No. " & Documento & " es Impreso o esta Cancelado," & vbCrLf & "No se puede eliminar la Nota de Crédito", vbCritical, "Uniformes Altima"
            
            End If
                
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            MsgBox "No existe el No. Nota de Crédito que ingreso", vbCritical, "Uniformes Altima"
                
        End If
        
        mi_conexion.Close
        Set mi_conexion = Nothing
    
    End If
    
End Sub

'Private Sub Timer1_Timer()
'    CAT = Right(CAT, 1) + Mid(CAT, 1, Len(CAT) - 1)
'    MENU.Caption = CAT
'End Sub

Public Function fFileDialogSnapshot() As String
    ' Calls the API File Open Dialog Window
    ' Returns full path to existing Snapshot File

    On Error GoTo Err_fFileDialog

    ' Call the File Common Dialog Window
    Dim clsDialog As Object

    Dim strTemp   As String

    Dim strFname  As String

    'Set clsDialog = New CommonD

    ' Fill in our structure
    ' I'll leave in how to select Gif and Jpeg to
    ' show you how to build the Filter in case you want
    ' to use this code in another project.

    'clsDialog.Filter = "ALL (*.*)" & Chr$(0) & "*.*" & Chr$(0)
    '

    CommonD.DialogTitle = "Por favor Seleccione un archivo Snapshot..."
    CommonD.FileName = ""
    CommonD.Filter = "SNAPSHOT (*.SNP)" & Chr$(0) & "*.SNP" & Chr$(0)
    CommonD.MaxFileSize = 256
    CommonD.Max = 256

    CommonD.InitDir = "C:\"
    CommonD.DefaultExt = vbNullString

    ' Display the File Dialog
    CommonD.ShowOpen
    'If CommonD.FileName <> "" Then
    '
    'End If

    ' See if user clicked Cancel or even selected
    ' the very same file already selected
    strFname = CommonD.FileName

    If Len(strFname & vbNullString) = 0 Then
        ' Do nothing. Add your desired error logic here.
    End If

    ' Return File Path and Name
    fFileDialogSnapshot = strFname

Exit_fFileDialog:

    Err.Clear
    Set clsDialog = Nothing

    Exit Function

Err_fFileDialog:
    fFileDialogSnapshot = ""
    MsgBox Err.Description, vbOKOnly, Err.Source & ":" & Err.Number

    Resume Exit_fFileDialog

End Function

Public Sub MuestraMensaje()

    'Aparece la Pantalla de Proceso
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientras se muestra el Reporte."
    LbCaso.Caption = "Abriendo..."
    'Entra al procedimiento
    Set_Barra
    
    
    DibujaBarra (3 / 4)

End Sub

Public Sub OcultaMensaje()

    DibujaBarra (1 / 2)
    
    'DesAparece la Pantalla de Proceso
    FProceso.Visible = False
    
End Sub

Private Sub depuracionBase()
        
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMADepurado.mdb;Persist Security Info=False"
    'ist201009 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD_Depurado & ";Persist Security Info=False"
    'ist201009 mi_conexion.ConnectionString = Cad_Conexion_DB_Depuracion
    'ist201009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    Dim registro As Integer

    'Consulta para saber si el cliente no esta dado de baja
    Set mi_recordset = New ADODB.Recordset

    'ist201009
    '    Query = "SELECT NoPedido" & _
    '    " FROM TPedidos" & _
    '    " WHERE FechaEntrega Between #01/01/2003# AND #31/08/2007#" & _
    '    " ORDER BY FechaEntrega"
    '    mi_recordset.ActiveConnection = mi_conexion
    '    mi_recordset.CursorLocation = adUseClient
    '    mi_recordset.CursorType = adOpenForwardOnly
    '    mi_recordset.LockType = adLockReadOnly
    '    mi_recordset.Source = Query
    '    mi_recordset.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute Consulta767 '20030101','20070831'", mi_conexion, mi_recordset, False, False)
    
    List1.Clear

    While Not mi_recordset.EOF
        
        List1.AddItem mi_recordset("NoPedido").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Set mi_recordset = New ADODB.Recordset

    'ist201009
    '    Query = "SELECT NoPedido" & _
    '    " FROM TPedidos" & _
    '    " WHERE FechaEntrega Between #01/01/2003# AND #31/08/2007#" & _
    '    " ORDER BY FechaEntrega"
    '    mi_recordset.ActiveConnection = mi_conexion
    '    mi_recordset.CursorLocation = adUseClient
    '    mi_recordset.CursorType = adOpenForwardOnly
    '    mi_recordset.LockType = adLockReadOnly
    '    mi_recordset.Source = Query
    '    mi_recordset.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute Consulta768 '20030101','20070831'", mi_conexion, mi_recordset, False, False)
    
    'Si no esta no esta dado de baja
    While Not mi_recordset.EOF

        ' MsgBox "El cliente tiene pedidos relacionados", vbCritical
        'Else

        'ist201009 Query = "DELETE * From TAvances WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar120 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TCierrePed Where NoPedido ='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar121 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TPedidosFac WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar122 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TPersonalXCan WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar123 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TPersonal WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar124 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TPedXMod WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar125 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        'ist201009 Query = "DELETE * From TPedidos WHERE NoPedido='" & mi_recordset("NoPedido").Value & "'"
        Query = "Execute Eliminar126 '" & mi_recordset("NoPedido").value & "'"
        '                        mi_conexion.Execute Query, registro, adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

        If registro > 0 Then
            MsgBox "Pedido ELiminado" & mi_recordset("NoPedido").value

        Else

            MsgBox "Error para eliminar"
        End If
    
        mi_recordset.MoveNext
        
    Wend

    'End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    mi_conexion.Close
    Set mi_conexion = Nothing
    
End Sub

Private Sub abreArchivo(ByVal cadena As String)

    Dim objFso              As Object                   'Variable para la creacion del FileSystemObject

    Dim objArchivo          As Object               'Variable para la creacion del archivo

    Dim intPosicionDiagonal As Integer     'Variable que trae la posicion de la "\"

    Dim strDirectorio       As String            'Variable que trae el path hasta la ultima "\"

    Dim strExiste           As String                'Variable que trae el directorio

    Dim strSubdirectorio    As String         'Variable que asigna el path a crear

    Dim strLinea            As String
    
    'Variable que trae el año, Variable que trae el mes, variable del nombre del archivo
    Dim strAnio             As String, strNombreArchivo As String, strMes As String
    
    strLinea = cadena           'Variable en la que es asignada la informacion para el block de notas
    strMes = Format(Date, "mmmm")        'Variable q regresa el mes para construir
    strAnio = Format(Date, "YYYY") 'Variable que trae el año
    
    'Variable a la que se le asigna el path del archivo
    strNombreArchivo = "BASE\Log Contabilidad\" & strMes & "_" & strAnio & ".txt"
    'Variable que trae el valor del path hasta la ultima diagonal inversa
    strDirectorio = Mid(strNombreArchivo, 1, InStrRev(strNombreArchivo, "\"))
    
    'Variable que trae el nombre del directorio
    strExiste = Dir("\\Unialtima\" & strDirectorio)
    
    'Valida  si existe el directorio en el que se desea guardar el archivo
    If strExiste = "" Then     'Si no existe crea el path del archivo
        intPosicionDiagonal = InStr(1, strNombreArchivo, "\")     'Variable que trae la posicion de la primera concurrencia antes de la primer "\"
                 
        Do While intPosicionDiagonal <> 0      'Ciclo para la creacion de los subdirectorios
            strSubdirectorio = Mid(strNombreArchivo, 1, intPosicionDiagonal) 'Variable que va asignando el path
        
            'Condicion para saber si despues de la ultima "\" viene vacio, crea el directorio
            If Dir("\\Unialtima\" & strSubdirectorio, vbDirectory) = "" Then
                MkDir "\\Unialtima\" & strSubdirectorio
            End If

            intPosicionDiagonal = InStr(Len(strSubdirectorio) + 1, strNombreArchivo, "\")
        Loop
    
        Set objFso = CreateObject("Scripting.FileSystemObject")        'Variable que crea un objeto de archivo

        'Saber si existe el archivo o hay que crearlo
        If (objFso.FileExists("\\Unialtima\" & strNombreArchivo)) = False Then
        
            Set objArchivo = objFso.CreateTextFile("\\Unialtima\" & strNombreArchivo, True)       'Variable que crea el archivo de texto
        
        Else
            
            Set objArchivo = objFso.OpenTextFile("\\Unialtima\" & strNombreArchivo, 8)      'Variable que abre el archivo de texto para escribir
            
        End If
        
        objArchivo.WriteLine (strLinea)       'Funcion que escribe en una linea de texto el resultado de la variable linea
        
        objArchivo.Close       'Cierra el archivo
        Set objArchivo = Nothing
        Set objFso = Nothing
        
    Else
        
        Set objFso = CreateObject("Scripting.FileSystemObject")        'Variable que crea un objeto de archivo

        'Saber si existe el archivo o hay que crearlo
        If (objFso.FileExists("\\Unialtima\" & strNombreArchivo)) = False Then
        
            Set objArchivo = objFso.CreateTextFile("\\Unialtima\" & strNombreArchivo, True)       'Variable que crea el archivo de texto
        
        Else
            
            Set objArchivo = objFso.OpenTextFile("\\Unialtima\" & strNombreArchivo, 8)      'Variable que abre el archivo de texto para escribir
            
        End If
        
        objArchivo.WriteLine (strLinea)       'Funcion que escribe en una linea de texto el resultado de la variable linea
        
        objArchivo.Close       'Cierra el archivo
        Set objArchivo = Nothing
        Set objFso = Nothing
        
    End If      'Cierra la condicion del path
    
End Sub

Private Sub MnuServicioCliente_Click(Index As Integer)
    'Abre los Catalogos del Menu Servicio al Cliente
    
    Select Case Index

        Case 0
            vMenuSolicitudSastre = "ServicioAlCliente"
            Load LstSolicitudSastre
            LstSolicitudSastre.Show vbModal
            
        Case 1
            Load TomaAjustesPorPedido
            TomaAjustesPorPedido.Show vbModal

        Case 2
            Load AvancesDeCostura
            AvancesDeCostura.Show vbModal
    
    End Select

End Sub

Private Sub MnuCatServicioCliente_Click(Index As Integer)

    'Abre los Catalopgos del Menu Servicio al Cliente
    Select Case Index

        Case 0
            LstCatTipoAjustes.Show vbModal

        Case 1
            LstCatActividades.Show vbModal
        
        Case 2
            LstCatPersonalCostura.Show vbModal
            
        Case 3
            LstCatMatSastres.Show vbModal
            
        Case 4
            LstCatCorreosNotificaciones.Show vbModal
            
    End Select

End Sub

Private Sub MnuRepServicioCliente_Click(Index As Integer)
    'Abre los Catalogos del Menu Servicio al Cliente
    
    Select Case Index

        Case 0
            frmImprimirActAsignadasSastres.Show vbModal

        Case 1
            frmImprimirActRealizadasSastres.Show vbModal

        Case 2
            frmImprimirAvancesPrendas.Show vbModal

        Case 3
            frmImprimirAvancesMarcadoPorSastre.Show vbModal

        Case 4
            frmImprimirAvancesCosturaPorOperario.Show vbModal
    End Select

End Sub

