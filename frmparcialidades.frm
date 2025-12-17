VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PARCIALIDADES 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Parcialidades"
   ClientHeight    =   6225
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6405
   Icon            =   "frmparcialidades.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   6405
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo5 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   1560
      TabIndex        =   74
      Top             =   1800
      Width           =   1455
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   360
      MouseIcon       =   "frmparcialidades.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Agregar un Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   2280
      MouseIcon       =   "frmparcialidades.frx":0AAE
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":0DB8
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Buscar un Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   1320
      MouseIcon       =   "frmparcialidades.frx":12FB
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":1605
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Guardar un Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   3240
      MouseIcon       =   "frmparcialidades.frx":1ACC
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":1DD6
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Modificar el Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Anular"
      Height          =   735
      Left            =   4200
      MouseIcon       =   "frmparcialidades.frx":222B
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":2535
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   5160
      MouseIcon       =   "frmparcialidades.frx":283F
      MousePointer    =   99  'Custom
      Picture         =   "frmparcialidades.frx":2B49
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Salir de la Ventana"
      Top             =   5040
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Descripcion de la Parcialidad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   2295
      Left            =   120
      TabIndex        =   24
      Top             =   2640
      Width           =   6135
      Begin VB.TextBox Text8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   2280
         TabIndex        =   9
         Top             =   1920
         Width           =   1575
      End
      Begin VB.TextBox Text10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   4200
         TabIndex        =   10
         Top             =   1920
         Width           =   1815
      End
      Begin VB.TextBox Text7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   4440
         TabIndex        =   7
         Top             =   720
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel Label5 
         Height          =   1215
         Left            =   120
         OleObjectBlob   =   "frmparcialidades.frx":2E53
         TabIndex        =   69
         Top             =   240
         Width           =   4215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   4440
         OleObjectBlob   =   "frmparcialidades.frx":2EB1
         TabIndex        =   70
         Top             =   360
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   4200
         OleObjectBlob   =   "frmparcialidades.frx":2F2B
         TabIndex        =   71
         Top             =   1560
         Width           =   1815
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   2280
         OleObjectBlob   =   "frmparcialidades.frx":2FAD
         TabIndex        =   72
         Top             =   1560
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "frmparcialidades.frx":3013
         TabIndex        =   73
         Top             =   1560
         Width           =   1695
      End
   End
   Begin VB.TextBox Text5 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   4920
      TabIndex        =   5
      Top             =   1440
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Top             =   720
      Width           =   1335
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   1080
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   2
      Top             =   1440
      Width           =   1335
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   4920
      TabIndex        =   4
      Top             =   1080
      Width           =   1335
   End
   Begin VB.TextBox Text6 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   2160
      Width           =   4695
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   4920
      TabIndex        =   3
      Top             =   720
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173539329
      CurrentDate     =   38718
      MinDate         =   38718
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   480
      Picture         =   "frmparcialidades.frx":3083
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   25
      Top             =   5160
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   1320
      Picture         =   "frmparcialidades.frx":351D
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   26
      Top             =   5160
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   2400
      Picture         =   "frmparcialidades.frx":3827
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   27
      Top             =   5160
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmparcialidades.frx":3D6A
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   68
      Top             =   5955
      Width           =   6405
      _ExtentX        =   11298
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
            Object.Width           =   5636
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
      Left            =   120
      TabIndex        =   75
      Top             =   1800
      Width           =   705
   End
   Begin VB.Label Label50 
      Caption         =   "Label50"
      Height          =   255
      Left            =   5880
      TabIndex        =   67
      Top             =   5040
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label49 
      Caption         =   "Label49"
      Height          =   255
      Left            =   5880
      TabIndex        =   66
      Top             =   5520
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   5880
      TabIndex        =   65
      Top             =   5280
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   6000
      TabIndex        =   64
      Top             =   360
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   6000
      TabIndex        =   63
      Top             =   120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label45 
      Caption         =   "Label45"
      Height          =   255
      Left            =   3240
      TabIndex        =   62
      Top             =   3960
      Width           =   615
   End
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   3240
      TabIndex        =   61
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label Label43 
      Caption         =   "Label43"
      Height          =   255
      Left            =   3240
      TabIndex        =   60
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label Label42 
      Caption         =   "Label42"
      Height          =   255
      Left            =   3240
      TabIndex        =   59
      Top             =   3240
      Width           =   615
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   3240
      TabIndex        =   58
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   3240
      TabIndex        =   57
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   2400
      TabIndex        =   56
      Top             =   4200
      Width           =   615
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
      Left            =   2280
      TabIndex        =   55
      Top             =   120
      Width           =   1095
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
      Left            =   3480
      TabIndex        =   54
      Top             =   120
      Width           =   3855
   End
   Begin VB.Label Label38 
      Caption         =   "Label38"
      Height          =   255
      Left            =   2400
      TabIndex        =   53
      Top             =   3960
      Width           =   615
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   2400
      TabIndex        =   52
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   2400
      TabIndex        =   51
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label Label35 
      Caption         =   "Label35"
      Height          =   255
      Left            =   2400
      TabIndex        =   50
      Top             =   3240
      Width           =   615
   End
   Begin VB.Label Label34 
      Caption         =   "Label34"
      Height          =   255
      Left            =   2400
      TabIndex        =   49
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label Label33 
      Caption         =   "Label33"
      Height          =   255
      Left            =   2400
      TabIndex        =   48
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   1080
      TabIndex        =   47
      Top             =   4440
      Width           =   615
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   1080
      TabIndex        =   46
      Top             =   4200
      Width           =   615
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   255
      Left            =   1080
      TabIndex        =   45
      Top             =   3960
      Width           =   615
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   1080
      TabIndex        =   44
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   1080
      TabIndex        =   43
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   1080
      TabIndex        =   42
      Top             =   3240
      Width           =   615
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   1080
      TabIndex        =   41
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   1080
      TabIndex        =   40
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label22 
      Caption         =   "Label22"
      Height          =   255
      Left            =   360
      TabIndex        =   39
      Top             =   4440
      Width           =   615
   End
   Begin VB.Label Label21 
      Caption         =   "Label21"
      Height          =   255
      Left            =   360
      TabIndex        =   38
      Top             =   4200
      Width           =   615
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      Height          =   255
      Left            =   360
      TabIndex        =   37
      Top             =   3960
      Width           =   615
   End
   Begin VB.Label Label19 
      Caption         =   "Label19"
      Height          =   255
      Left            =   360
      TabIndex        =   36
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label Label18 
      Caption         =   "Label18"
      Height          =   255
      Left            =   360
      TabIndex        =   35
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label Label17 
      Caption         =   "Label17"
      Height          =   255
      Left            =   360
      TabIndex        =   34
      Top             =   3240
      Width           =   615
   End
   Begin VB.Label Label16 
      Caption         =   "Label16"
      Height          =   255
      Left            =   360
      TabIndex        =   33
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      Height          =   255
      Left            =   360
      TabIndex        =   32
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   255
      Left            =   3000
      TabIndex        =   31
      Top             =   1440
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   3000
      TabIndex        =   30
      Top             =   1200
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   3000
      TabIndex        =   29
      Top             =   960
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   3000
      TabIndex        =   28
      Top             =   720
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Parcialidad:"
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
      TabIndex        =   23
      Top             =   720
      Width           =   1575
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   120
      Picture         =   "frmparcialidades.frx":3F9E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   2025
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Factura Liga:"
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
      TabIndex        =   22
      Top             =   1080
      Width           =   1455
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
      Left            =   3360
      TabIndex        =   21
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "No Pago:"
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
      TabIndex        =   20
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Parcialidad:"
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
      Left            =   3360
      TabIndex        =   19
      Top             =   720
      Width           =   1455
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
      Left            =   120
      TabIndex        =   18
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label59 
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Pagos:"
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
      Left            =   3360
      TabIndex        =   17
      Top             =   1440
      Width           =   1575
   End
End
Attribute VB_Name = "PARCIALIDADES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA PARCIALIDADES ******************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de las parcialidades hechas
'             en el departamento de contabilidad, los datos se almacenan en la
'             tabla de TParcialidades.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando   As Command

'ist181009 Dim mi_conexion As Connection
'ist181009 Dim mi_recordset As Recordset
'ist181009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim rst1         As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer

Dim objeto

Dim SubTotalInicial As Double

Dim subtotalfinal   As Double

Dim Iva             As Double

Dim PorIVA          As Double

Dim totalfactura    As Double

Dim Salir           As Integer

Dim Factura         As Double

Dim FechaFac        As String

Dim Impuesto1Id     As Integer

Private Sub Combo5_Click()
    Impuesto1Id = Combo5.ItemData(Combo5.ListIndex)
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    
    'ist181009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist181009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)

    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Parcialidades"
    LlenaCombo5

    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = 0
    Text8 = 0
    Text9 = 0
    Text10 = 0
    dt1 = Date
    Text1.MaxLength = 10
    Text2.MaxLength = 10
    Text3.MaxLength = 1
    Text1.MaxLength = 15
    Text5.MaxLength = 3
    Text7.MaxLength = 13
    Text8.MaxLength = 13
    Text9.MaxLength = 13
    Text10.MaxLength = 13
    Text4.Enabled = False
    Text5.Enabled = False
    Text6.Enabled = False
    dt1.Enabled = False
    '    Combo5.Enabled = False
    Text7.Enabled = False
    Text8.Enabled = False
    Text9.Enabled = False
    Text10.Enabled = False
    Text7.Visible = False
    Text8.Visible = False
    Text9.Visible = False
    Text10.Visible = False
    Label57.Visible = False
    Label58.Visible = False
    cmdModificar.Enabled = False
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Siempre es recomendable asignar Nothing al formulario...
    Set PARCIALIDADES = Nothing
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        
        If Text1.Text = "" Then
            MsgBox "Introduce el No. de Parcialidad.", vbExclamation + vbOKOnly
            Text1.SetFocus

            Exit Sub
        
        ElseIf Text2.Text = "" Then
            MsgBox "Introduce un No. de FacturaLiga", vbExclamation, "Uniformes Altima"
            Text2.SetFocus

            Exit Sub
            
        ElseIf Text3.Text = "" Then
            MsgBox "Introduce un No. de Pago menor a 6", vbExclamation, "Uniformes Altima"
            Text3.SetFocus

            Exit Sub

        ElseIf Combo5.Text = "" Then
            MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
            Combo5.SetFocus

            Exit Sub

        End If
        
        'Consulta para saber si la parcialidad ya esta dada de alta
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta569 " & Text1.Text, mi_conexion, mi_recordset, False, False)

        Set Label11.DataSource = mi_recordset
        Label11.DataField = "NoParcialidad"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Si la parcialidad no esta agregada
        If Label11 = "" Then
            'Consulta para saber si la factura no esta & _
             cancelada y que exista
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta570 " & Text2.Text, mi_conexion, mi_recordset, False, False)
    
            Set Label12.DataSource = mi_recordset
            Label12.DataField = "NoFacturaLiga"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si la factura no existe
            If Label12 = "" Then
                MsgBox "No existe ningún No. de facturaLiga capturado en la base de datos, verifica de que exista la factura.", vbCritical, "No. de Factura Incorrecto"
                Text2.SetFocus

                Exit Sub

            Else
                'Consulta para saber si el No de pago no esta agregado
                'Y no esta cancelado
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta571 " & Text2.Text & "," & Text3.Text, mi_conexion, mi_recordset, False, False)
            
                Set Label13.DataSource = mi_recordset
                Label13.DataField = "NoPago"
                    
                mi_recordset.Close
                Set mi_recordset = Nothing
                    
                'Si el pago ya esta agregado
                If Label13 <> "" Then
                    MsgBox "Ya esta capturada la forma de pago que digitaste.", vbCritical, "No. de pago Incorrecto"
                    Text3.SetFocus

                    Exit Sub

                Else
                    'Si el pago no esta agregado
                        
                    'Consulta para traer los totales de la FacturaLiga
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta572 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                        
                    Set Label38.DataSource = mi_recordset
                    Label38.DataField = "TotalFac"
                    Set Label48.DataSource = mi_recordset
                    Label48.DataField = "TipoDoc"
                        
                    Dim parcialtotfac As Double

                    Dim parcialtotNot As Double

                    Dim parcialtot    As Double

                    parcialtotfac = 0
                    parcialtotNot = 0
                    parcialtot = 0
                        
                    While Not mi_recordset.EOF
                            
                        If Label48 = 1 Then
                                
                            'Dar formato a los valores de la factura total
                            parcialtotfac = parcialtotfac + Label38

                            If parcialtotfac <> 0 Then
                                parcialtotfac = Format(parcialtotfac, "##########.##")

                                If parcialtotfac = Format(parcialtotfac, "##########.") Then
                                    parcialtotfac = Format(parcialtotfac, "##########")
                                End If
                            End If
                                
                        ElseIf Label48 = 2 Then
                            
                            'Dar formato a los valores de la nota de credito total
                            parcialtotNot = parcialtotNot + (Label38 * -1)

                            If parcialtotNot <> 0 Then
                                parcialtotNot = Format(parcialtotNot, "##########.##")

                                If parcialtotNot = Format(parcialtotNot, "##########.") Then
                                    parcialtotNot = Format(parcialtotNot, "##########")
                                End If
                            End If
                            
                        End If
                            
                        mi_recordset.MoveNext

                    Wend
                        
                    'Variable que almacena la cantidad total de las facturas ligas Capturadas
                    parcialtot = parcialtotfac + parcialtotNot
                        
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                        
                    'Consulta para traer los datos de la parcialidad
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta573 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                
                    Set Label33.DataSource = mi_recordset
                    Label33.DataField = "MontoTotalParc1"
                    Set Label34.DataSource = mi_recordset
                    Label34.DataField = "MontoTotalParc2"
                    Set Label35.DataSource = mi_recordset
                    Label35.DataField = "MontoTotalParc3"
                    Set Label36.DataSource = mi_recordset
                    Label36.DataField = "MontoTotalParc4"
                    Set Label37.DataSource = mi_recordset
                    Label37.DataField = "MontoTotalParc5"
                         
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                        
                    'Se establecen valores iniciales
                    Dim sumainicial As Double

                    Dim parcial1    As Double

                    Dim parcial2    As Double

                    Dim parcial3    As Double

                    Dim parcial4    As Double

                    Dim parcial5    As Double
                        
                    sumainicial = 0
                    parcial1 = 0
                    parcial2 = 0
                    parcial3 = 0
                    parcial4 = 0
                    parcial5 = 0
                        
                    'Dar formato a los valores de la parcialidad1
                    parcial1 = Label33

                    If parcial1 = 0 Then
                        parcial1 = 0
                    Else
                        parcial1 = Format(parcial1, "##########.##")

                        If parcial1 = Format(parcial1, "##########.") Then
                            parcial1 = Format(parcial1, "##########")
                        End If
                    End If
                        
                    'Dar formato a los valores de la parcialidad2
                    parcial2 = Label34

                    If parcial2 = 0 Then
                        parcial2 = 0
                    Else
                        parcial2 = Format(parcial2, "##########.##")

                        If parcial2 = Format(parcial2, "##########.") Then
                            parcial2 = Format(parcial2, "##########")
                        End If
                    End If
                        
                    'Dar formato a los valores de la parcialidad3
                    parcial3 = Label35

                    If parcial3 = 0 Then
                        parcial3 = 0
                    Else
                        parcial3 = Format(parcial3, "##########.##")

                        If parcial3 = Format(parcial3, "##########.") Then
                            parcial3 = Format(parcial3, "##########")
                        End If
                    End If
                        
                    'Dar formato a los valores de la parcialidad4
                    parcial4 = Label36

                    If parcial4 = 0 Then
                        parcial4 = 0
                    Else
                        parcial4 = Format(parcial4, "##########.##")

                        If parcial4 = Format(parcial4, "##########.") Then
                            parcial4 = Format(parcial4, "##########")
                        End If
                    End If
                        
                    'Dar formato a los valores de la parcialidad5
                    parcial5 = Label37

                    If parcial5 = 0 Then
                        parcial5 = 0
                    Else
                        parcial5 = Format(parcial5, "##########.##")

                        If parcial5 = Format(parcial5, "##########.") Then
                            parcial5 = Format(parcial5, "##########")
                        End If
                    End If
                        
                    'sumar todos los totales de las parcialidades
                    sumainicial = parcial1 + parcial2 + parcial3 + parcial4 + parcial5

                    If sumainicial = 0 Then
                        sumainicial = 0
                    Else
                        sumainicial = Format(sumainicial, "##########.##")

                        If sumainicial = Format(sumainicial, "##########.") Then
                            sumainicial = Format(sumainicial, "##########")
                        End If
                    End If
                        
                    'Busca el porcentaje del iva en la tabla de impuestos
                        
                    Set rst1 = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, rst1, False, False)
    
                    PorIVA = 0

                    If Not rst1.EOF Then
                        PorIVA = rst1.Fields("Porcentaje")
                    End If
        
                    rst1.Close
                    Set rst1 = Nothing
                
                    'Si la suma total de las parcialidades es igual & _
                     al total de la facturaLiga o la suma total de parcialidades & _
                     es mayor a el total de la facturaLiga.

                    If sumainicial = parcialtot Or sumainicial > parcialtot Then
                        MsgBox "Ya no se pueden agregar mas parcialidades para esta factura." & vbCrLf & "El resultado total de las Facturas Ligas caluladas es de: " & parcialtot & vbCrLf & " Y la suma de las parcialidades capturadas es de: " & sumainicial & vbCrLf & "   ¡ó tal vez la factura ya esta cubierta en su totalidad!", vbCritical, "La Factura ya ha sido completada o rebasa el limite"
                        ' Exit Sub
                        'ElseIf parcialtot < 0 Then
                        
                    Else

                        Dim i As Integer

                        'Ciclo para recorrer que no se salte los & _
                         numeros de pagos de las parcialidades, es decir & _
                         que los pagos vayan de manera consecutiva

                        For i = Text3.Text - 1 To 1 Step -1
                            
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute Consulta574 " & Text2.Text & "," & i, mi_conexion, mi_recordset, False, False)
                        
                            Set Label23.DataSource = mi_recordset
                            Label23.DataField = "NoPago"
                            Label23 = Label23
                                
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                                
                            'Si esta vacio
                            If Label23 = "" Then
                                MsgBox "La forma de pago debe ser consecutivo," & vbCrLf & "verifica que lleves los numeros de pago de manera consecutiva.", vbInformation, "Hay No. de Pagos Vacios"
                                Text3.SetFocus

                                Exit Sub

                            End If

                        Next
                                           
                        'Cambiar el nombre al Botón
                        cmdAgregar.Caption = "Cancelar"
                        cmdAgregar.Picture = Picture3.Picture
                        cmdAgregar.ToolTipText = "Cancelar"
                        'Cambiar las propiedades de los controles
                        Text7.Visible = True
                        Text8.Visible = True
                        Text9.Visible = True
                        Text10.Visible = True
                        Text1.Enabled = False
                        Text2.Enabled = False
                        Text3.Enabled = False
                        dt1.Enabled = True
                        '                            LlenaCombo5
                        '                            Combo5.Enabled = True
                        Text5.Enabled = False
                        Text6.Enabled = True
                        Text10.Enabled = True
                        dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                        cmdGuardar.Enabled = True
                        cmdBuscar.Enabled = False
                        cmdModificar.Enabled = True
                        cmdEliminar.Enabled = False
                        cmdCerrar.Enabled = False
                            
                        'Consulta para traer los porcentajes de cada Pago & _
                         asi como el pedido y el total de las facturas ligas & _
                         con clave de Documento 1 es decir todas las facturas
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta575 " & Text2.Text, mi_conexion, mi_recordset, False, False)

                        Set Label46.DataSource = mi_recordset
                        Label46.DataField = "NoDocumento"
                        Set Label15.DataSource = mi_recordset
                        Label15.DataField = "NoPedido"
                        Set Label16.DataSource = mi_recordset
                        Label16.DataField = "TotalFac"
                        Set Label17.DataSource = mi_recordset
                        Label17.DataField = "Porcentaje1"
                        Set Label18.DataSource = mi_recordset
                        Label18.DataField = "Porcentaje2"
                        Set Label19.DataSource = mi_recordset
                        Label19.DataField = "Porcentaje3"
                        Set Label20.DataSource = mi_recordset
                        Label20.DataField = "Porcentaje4"
                        Set Label21.DataSource = mi_recordset
                        Label21.DataField = "Porcentaje5"
                        Set Label22.DataSource = mi_recordset
                        Label22.DataField = "FechaFactura"
                            
                        'Variables para almacenar la suma de las facturas ligas
                        Dim sumaparc1    As Double

                        Dim sumaparc2    As Double

                        Dim sumaparc3    As Double

                        Dim sumaparc4    As Double

                        Dim sumaparc5    As Double

                        Dim sumatotalfac As Double
                            
                        sumaparc1 = 0
                        sumaparc2 = 0
                        sumaparc3 = 0
                        sumaparc4 = 0
                        sumaparc5 = 0
                        sumatotalfac = 0
                            
                        While Not mi_recordset.EOF
                                
                            'Se asigna el No de la Factura Original
                            Factura = Label46
                                
                            'Se asigna la fecha de la Factura Original
                            FechaFac = Label22
                                
                            'Se asigna el No. de Pedido
                            Text4.Text = Label15
                                                      
                            'Inicia las condiciones de Pago
                            Dim totalcondiciones As Integer

                            totalcondiciones = "0"
                                                        
                            'Si las condiciones de pago vienen nulas o vacias
                            If Label17 <> 0 Then
                                totalcondiciones = 1
                            End If
                                
                            If Label18 <> 0 Then
                                totalcondiciones = 2
                            End If
                                
                            If Label19 <> 0 Then
                                totalcondiciones = 3
                            End If
                                
                            If Label20 <> 0 Then
                                totalcondiciones = 4
                            End If
                                
                            If Label21 <> 0 Then
                                totalcondiciones = 5
                            End If
                                           
                            'Se asigna el No pago y se muestra la etiqueta de pago
                            If Text3 <= totalcondiciones Then
                                If Text3.Text = 1 Then
                                    Label5.Caption = "Primer pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 2 Then
                                    Label5.Caption = "Segundo pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 3 Then
                                    Label5.Caption = "Tercer pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 4 Then
                                    Label5.Caption = "Cuarto pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 5 Then
                                    Label5.Caption = "Quinto pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                'Se realiza el No. total de pagos
                                Text5.Text = Text3.Text & "/" & totalcondiciones
                            Else

                                'Se asigna el No pago y se muestra la etiqueta de pago
                                If Text3.Text = 1 Then
                                    Label5.Caption = "Primer pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 2 Then
                                    Label5.Caption = "Segundo pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 3 Then
                                    Label5.Caption = "Tercer pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 4 Then
                                    Label5.Caption = "Cuarto pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                If Text3.Text = 5 Then
                                    Label5.Caption = "Quinto pago por la fabricación" & " de uniformes para dama tipo traje sastre de su pedido" & " según Factura: " & Factura & " emitida en fecha: " & FechaFac
                                End If
                                    
                                'Se realiza el No. total de pagos
                                Text5.Text = Text3.Text & "/" & Text3.Text
                            End If
                                
                            'se da formato al total de la factura(text10)
                                
                            If Text3.Text = 1 Then
                                Call calcular_totales(Label17, Label16, PorIVA, parcialtot, sumainicial)
                            ElseIf Text3.Text = 2 Then
                                Call calcular_totales(Label18, Label16, PorIVA, parcialtot, sumainicial)
                            ElseIf Text3.Text = 3 Then
                                Call calcular_totales(Label19, Label16, PorIVA, parcialtot, sumainicial)
                            ElseIf Text3.Text = 4 Then
                                Call calcular_totales(Label20, Label16, PorIVA, parcialtot, sumainicial)
                            ElseIf Text3.Text = 5 Then
                                Call calcular_totales(Label21, Label16, PorIVA, parcialtot, sumainicial)
                            End If
                                
                            mi_recordset.MoveNext

                        Wend
                            
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        dt1.SetFocus
                    End If
                End If

                'End If
            End If

        Else
            'La parcialidad ya esta agregada
            MsgBox "El No. de Parcialidad ya existe, no se puede agregar", vbCritical, "Error al Agregar el No. de Parcialidad"
            Text1.SetFocus
        End If
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text1.Enabled = True
        Text2.Enabled = True
        Text3.Enabled = True
        Text5.Enabled = False
        Text6.Enabled = False
        Text7.Enabled = False
        Text7.Visible = False
        Text8.Visible = False
        Text9.Visible = False
        Text10.Visible = False
        dt1.Enabled = False
        Combo5.Clear
        LlenaCombo5
        '        Combo5.Enabled = False
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        Text6.Text = ""
        Text7.Text = ""
        Text8.Text = ""
        Text9.Text = ""
        Text10.Text = ""
        dt1 = Date
        dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
        cmdBuscar.Enabled = True
        cmdGuardar.Enabled = False
        cmdModificar.Enabled = False
        cmdEliminar.Enabled = False
        cmdCerrar.Enabled = True
        Text1.SetFocus
    End If

End Sub

Private Sub calcular_totales(xPorcentaje, _
                             xTotalFac, _
                             xPorcentajeIVA, _
                             xParcialtot, _
                             xsumainicial)

    Dim xsumaparc     As Double

    Dim xsumatotalfac As Double
    
    'Se saca el total de la factura
    
    If xPorcentaje <> 0 Then
        xsumaparc = xsumaparc + (xPorcentaje / 100) * xTotalFac
    Else
        xsumatotalfac = xsumatotalfac + xTotalFac
        xsumaparc = xsumatotalfac - xsumainicial
    End If
    
    'Se asigna el total de la factura
    
    Text7.Text = xParcialtot
        
    'Se asigna el total de pago
    
    Text10.Text = xsumaparc
    
    'se da formato al total de la factura
        
    If Text10.Text <> 0 Then
        Text10.Text = Format(Text10.Text, "##########.##")

        If Text10.Text = Format(Text10.Text, "##########.") Then
            Text10.Text = Format(Text10.Text, "##########")
        End If
    End If
    
    'Se saca el IVA
        
    If xPorcentajeIVA = 0 Then
        Text8.Text = Text10.Text
    Else
        Text8.Text = Text10.Text / ((xPorcentajeIVA / 100) + 1)
    End If
                                        
    If Text8.Text <> 0 Then
        Text8.Text = Format(Text8.Text, "##########.##")

        If Text8.Text = Format(Text8.Text, "##########.") Then
            Text8.Text = Format(Text8.Text, "##########")
        End If
    End If
    
    'Se saca el subtotal1
    
    Text9.Text = Text10.Text - Text8.Text

    If Text9.Text <> 0 Then
        Text9.Text = Format(Text9.Text, "##########.##")

        If Text9.Text = Format(Text9.Text, "##########.") Then
            Text9.Text = Format(Text9.Text, "##########")
        End If
    End If

End Sub

Private Sub cmdBuscar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce un No. de Parcialidad a buscar", vbExclamation + vbOKOnly
        Text1.SetFocus
    
    Else
        'Consulta para saber si existe la parcialidad
        
        Set mi_recordset = New ADODB.Recordset

        'ist181009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT NoParcialidad" & _
        '              " FROM TParcialidades" & _
        '              " WHERE NoParcialidad=" & Text1.Text & ""
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta576 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        'si existe la parcialidad
        If Not mi_recordset.EOF Then
            mi_recordset.Close
            Set mi_recordset = Nothing
                    
            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
    
                ' NoPedido = Text1.Text
                'Consulta que trae los datos de la parcialidad
                Set mi_recordset = New ADODB.Recordset
    
                'ist181009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT NoParcialidad" & _
                '                      ", NoFacturaLiga, NoPago, NoPedido" & _
                '                      ", FechaParcialidad, TotalPagos" & _
                '                      ", SubtotalParcial, IvaParcial" & _
                '                      ", TotalParcialidad, ObservacionesParcial" & _
                '                      ", Status, FechaFac, Factura" & _
                '                      " FROM TParcialidades" & _
                '                      " WHERE NoParcialidad=" & Text1.Text & ""
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta577 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
                'Si existen datos de la parcialidad
                If mi_recordset.BOF Then
                    MsgBox "La Parcialidad No: " & Text1.Text & " que busca no existe", vbCritical, "Error al buscar la Parcialidad"
                    Text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                Else
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El Expediente ya esta cerrado
                    Label57.Visible = True
                    Label58.Visible = True
                    Text7.Visible = True
                    Text8.Visible = True
                    Text9.Visible = True
                    Text10.Visible = True
                    Text1.Enabled = False
                    Text2.Enabled = False
                    Text3.Enabled = False
                    dt1.Enabled = True
                    LlenaCombo5
                    '                    Combo5.Enabled = True
                    Text5.Enabled = False
                    Text6.Enabled = True
                    Text10.Enabled = True
                    dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                    cmdGuardar.Enabled = True
                    cmdAgregar.Enabled = False
                    cmdModificar.Enabled = True
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = False
                    
                    'Se llenan los registros en los controles correspondientes
                    'On Error Resume Next
                    Text2 = mi_recordset("NoFacturaLiga").value
                    Text3 = mi_recordset("NoPago").value
                    Text4 = mi_recordset("NoPedido").value
                    Text5 = mi_recordset("TotalPagos").value
                    dt1 = mi_recordset("FechaParcialidad").value
                    dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                    Combo5.Text = Trim(mi_recordset("Impuesto1").value)
                    Impuesto1Id = mi_recordset("Impuesto1Id").value
                    Text8 = mi_recordset("SubtotalParcial").value
                    Text9.Text = mi_recordset("IvaParcial").value
                    Text10.Text = mi_recordset("TotalParcialidad").value
                    Text6.Text = mi_recordset("ObservacionesParcial").value
                    Set Label39.DataSource = mi_recordset
                    Label39.DataField = "FechaFac"
                    Set Label47.DataSource = mi_recordset
                    Label47.DataField = "Factura"
                    Set Label58.DataSource = mi_recordset
                    Label58.DataField = "Status"
                    
                    'Consulta para traer la fecha de la factura & _
                     y el total de la factura

                    Dim totfac   As Double

                    Dim totnotas As Double

                    'Dim totalfactura As Double
                    
                    Set rst = New ADODB.Recordset
            
                    'ist181009
                    '                    rst.ActiveConnection = mi_conexion
                    '                    rst.CursorLocation = adUseClient
                    '                    rst.CursorType = adOpenForwardOnly
                    '                    rst.LockType = adLockReadOnly
                    '                    rst.Source = "SELECT TotalFac, TipoDoc" & _
                    '                    " FROM TFacturas" & _
                    '                    " WHERE NoFacturaLiga = " & Text2.Text & "" & _
                    '                    " AND Status<>'Cancelado'"
                    '                    rst.Open Options:=adCmdText
                    
                    Call usersesion.Consulta("Execute Consulta578 " & Text2.Text, mi_conexion, rst, False, False)
                    
                    totfac = 0
                    totnotas = 0

                    While Not rst.EOF
                        
                        If rst("TipoDoc").value = 1 Then
                            
                            'Dar formato a los valores de la factura total
                            totfac = totfac + rst("TotalFac").value

                            If totfac <> 0 Then
                                totfac = Format(totfac, "##########.##")

                                If totfac = Format(totfac, "##########.") Then
                                    totfac = Format(totfac, "##########")
                                End If
                            End If
                            
                        ElseIf rst("TipoDoc").value = 2 Then
                            
                            'Dar formato a los valores de la factura total
                            totnotas = totnotas + (rst("TotalFac").value * -1)

                            If totnotas <> 0 Then
                                totnotas = Format(totnotas, "##########.##")

                                If totnotas = Format(totnotas, "##########.") Then
                                    totnotas = Format(totnotas, "##########")
                                End If
                            End If
                        
                        End If
                        
                        rst.MoveNext

                    Wend
                    
                    'Se almacena el total de las facturas y notas de credito
                    Text7.Text = totfac + totnotas
                    
                    rst.Close
                    Set rst = Nothing
                    
                    'Si el pago de la factura es la 1
                    If Text3.Text = 1 Then
                        Label5.Caption = "Primer pago por la fabricación" & " de uniformes para dama tipo sastre de su pedido" & " según Factura: " & Label47 & " de la fecha: " & Label39
                    End If
                    
                    'Si el pago de la factura es la 2
                    If Text3.Text = 2 Then
                        Label5.Caption = "Segundo pago por la fabricación" & " de uniformes para dama tipo sastre de su pedido" & " según Factura: " & Label47 & " de la fecha: " & Label39
                    End If
                    
                    'Si el pago de la factura es la 3
                    If Text3.Text = 3 Then
                        Label5.Caption = "Tercer pago por la fabricación" & " de uniformes para dama tipo sastre de su pedido" & " según Factura: " & Label47 & " de la fecha: " & Label39
                    End If
                    
                    'Si el pago de la factura es la 4
                    If Text3.Text = 4 Then
                        Label5.Caption = "Cuarto pago por la fabricación" & " de uniformes para dama tipo sastre de su pedido" & " según Factura: " & Label47 & " de la fecha: " & Label39
                    End If
                    
                    'Si el pago de la factura es la 5
                    If Text3.Text = 5 Then
                        Label5.Caption = "Quinto pago por la fabricación" & " de uniformes para dama tipo sastre de su pedido" & " según Factura: " & Label47 & " de la fecha: " & Label39
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    dt1.SetFocus
                End If
            
                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                Text1.Enabled = True
                Text2.Enabled = True
                Text3.Enabled = True
                Text5.Enabled = False
                Text6.Enabled = False
                Text10.Enabled = False
                Text7.Visible = False
                Text8.Visible = False
                Text9.Visible = False
                Text10.Visible = False
                dt1.Enabled = False
                Combo5.Clear
                LlenaCombo5
                '                Combo5.Enabled = False
                Label57.Visible = False
                Label58.Visible = False
                Text1.Text = ""
                Text2.Text = ""
                Text3.Text = ""
                Text4.Text = ""
                Text5.Text = ""
                Text6.Text = ""
                Text7.Text = ""
                Text8.Text = ""
                Text9.Text = ""
                Text10.Text = ""
                dt1 = Date
                dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                cmdAgregar.Enabled = True
                cmdGuardar.Enabled = False
                cmdModificar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
                Text1.SetFocus
            End If

        Else
            'La paracialidad no existe
            MsgBox "El No. de Parcialidad no existe, verifique que escribio correctamente el No. de Parcialidad", vbCritical, "Error al Buscar el No. de Parcialidad"
            mi_recordset.Close
            Set mi_recordset = Nothing
            Text1.Text = ""
            Text1.SetFocus
        End If
    End If

End Sub

Private Sub cmdGuardar_Click()

    Dim i            As Long

    Dim sumainicial  As Double, sumafinal As Double

    Dim parcial1     As Double

    Dim parcial2     As Double

    Dim parcial3     As Double

    Dim parcial4     As Double

    Dim parcial5     As Double

    Dim TotalFac     As Double

    Dim TotalNotas   As Double

    Dim totalfactura As Double

    Dim modific      As Double

    Dim primero      As Double

    Dim segundo      As Double
    
    If MsgBox("<------- Los datos se van a guardar ------->" & vbCrLf & "¿Esta seguro que desea guardar los datos.?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    
        'Si el comando agregar esta editable
        If cmdAgregar.Enabled = True Then
            Set mi_recordset = New ADODB.Recordset

            'ist181009
            '            Query = "SELECT NoParcialidad" & _
            '            " FROM TParcialidades" & _
            '            " WHERE NoParcialidad = " & Text1.Text & ""
            '
            '            mi_recordset.ActiveConnection = mi_conexion
            '            mi_recordset.CursorLocation = adUseClient
            '            mi_recordset.CursorType = adOpenStatic
            '            mi_recordset.LockType = adLockOptimistic
            '            mi_recordset.Source = Query
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta579 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
            Set Label24.DataSource = mi_recordset
            Label24.DataField = "NoParcialidad"
    
            mi_recordset.Close
            Set mi_recordset = Nothing
    
            If Label24 <> "" Then
                MsgBox ("El No. de Parcialidad ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Parcialidad"
            Else
                'Consulta para traer los totales de cada parcialidad
                Set mi_recordset = New ADODB.Recordset
                
                'ist181009
                '                Query = "SELECT TotalFac, TipoDoc" & _
                '                " FROM TFacturas" & _
                '                " WHERE NoFacturaLiga = " & Text2.Text & "" & _
                '                " AND Status<>'Cancelado'"
                '
                '                mi_recordset.ActiveConnection = mi_conexion
                '                mi_recordset.CursorLocation = adUseClient
                '                mi_recordset.CursorType = adOpenStatic
                '                mi_recordset.LockType = adLockOptimistic
                '                mi_recordset.Source = Query
                '                mi_recordset.Open Options:=adCmdText
                
                Call usersesion.Consulta("Execute Consulta580 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                
                Set Label31.DataSource = mi_recordset
                Label31.DataField = "TotalFac"
                Set Label49.DataSource = mi_recordset
                Label49.DataField = "TipoDoc"
                
                totalfactura = 0
                TotalFac = 0
                TotalNotas = 0

                While Not mi_recordset.EOF
                            
                    If Label49 = 1 Then
                        
                        'Dar formato a los valores de la factura total
                        TotalFac = TotalFac + Label31

                        If TotalFac <> 0 Then
                            TotalFac = Format(TotalFac, "##########.##")

                            If TotalFac = Format(TotalFac, "##########.") Then
                                TotalFac = Format(TotalFac, "##########")
                            End If
                        End If
                        
                    ElseIf Label49 = 2 Then
                    
                        'Dar formato a los valores de la nota de credito total
                        TotalNotas = TotalNotas + (Label31 * -1)

                        If TotalNotas <> 0 Then
                            TotalNotas = Format(TotalNotas, "##########.##")

                            If TotalNotas = Format(TotalNotas, "##########.") Then
                                TotalNotas = Format(TotalNotas, "##########")
                            End If
                        End If
                    
                    End If
                    
                    mi_recordset.MoveNext

                Wend
                
                'Variable que almacena la cantidad total de las facturas ligas Capturadas
                totalfactura = TotalFac + TotalNotas

                If totalfactura <> 0 Then
                    totalfactura = Format(totalfactura, "##########.##")

                    If totalfactura = Format(totalfactura, "##########.") Then
                        totalfactura = Format(totalfactura, "##########")
                    End If
                End If
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Dar formato a los valores de la parcialidad total
                Set mi_recordset = New ADODB.Recordset

                'ist181009
                '                Query = "SELECT MontoTotalParc1" & _
                '                ", MontoTotalParc2, MontoTotalParc3" & _
                '                ", MontoTotalParc4, MontoTotalParc5" & _
                '                " FROM TTotParcialidades" & _
                '                " WHERE NoFacturaLiga = " & Text2.Text & ""
                '
                '                mi_recordset.ActiveConnection = mi_conexion
                '                mi_recordset.CursorLocation = adUseClient
                '                mi_recordset.CursorType = adOpenStatic
                '                mi_recordset.LockType = adLockOptimistic
                '                mi_recordset.Source = Query
                '                mi_recordset.Open Options:=adCmdText
                
                Call usersesion.Consulta("Execute Consulta581 " & Text2.Text, mi_conexion, mi_recordset, False, False)
        
                Set Label25.DataSource = mi_recordset
                Label25.DataField = "MontoTotalParc1"
                Set Label26.DataSource = mi_recordset
                Label26.DataField = "MontoTotalParc2"
                Set Label27.DataSource = mi_recordset
                Label27.DataField = "MontoTotalParc3"
                Set Label28.DataSource = mi_recordset
                Label28.DataField = "MontoTotalParc4"
                Set Label30.DataSource = mi_recordset
                Label30.DataField = "MontoTotalParc5"
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                                
                'Variables de cada parcialidad
                parcial1 = Label25
                parcial2 = Label26
                parcial3 = Label27
                parcial4 = Label28
                parcial5 = Label30
                
                sumainicial = 0

                'Se suman el total de las parcialidades
                'Si la parcialidad es <> 1
                If Text3.Text <> 1 Then
                    sumainicial = sumainicial + parcial1
                End If
                
                'Si la parcialidad es <> 2
                If Text3.Text <> 2 Then
                    sumainicial = sumainicial + parcial2
                End If
                
                'Si la parcialidad es <> 3
                If Text3.Text <> 3 Then
                    sumainicial = sumainicial + parcial3
                End If
                
                'Si la parcialidad es <> 4
                If Text3.Text <> 4 Then
                    sumainicial = sumainicial + parcial4
                End If
                
                'Si la parcialidad es <> 5
                If Text3.Text <> 5 Then
                    sumainicial = sumainicial + parcial5
                End If
                
                'Dim suma As Double
                
                If Text10.Text <> 0 Then
                    sumafinal = sumainicial + Format(Text10.Text, "##########.##")

                    If sumafinal <> 0 Then
                        sumafinal = Format(sumafinal, "##########.##")

                        If sumafinal = Format(sumafinal, "##########.") Then
                            sumafinal = Format(sumafinal, "##########")
                        End If
                    End If

                Else
                    sumafinal = sumainicial + 0
                End If

                'suma = suma + Text10.Text
                
                'Si la suma de las parcialidades es < o & _
                 igual al total de la factura

                If sumafinal <= totalfactura Then
                                    
                    'Variables de almacenamiento
                    modific = 0
                    primero = 0
                    segundo = 0
                    primero = Text8.Text
                    segundo = Text9.Text
                    modific = primero + segundo

                    If modific <> 0 Then
                        modific = Format(modific, "##########.##")

                        If modific = Format(modific, "##########.") Then
                            modific = Format(modific, "##########")
                        End If
                    End If
                    
                    'Si la suma del subtotal1(primero) y & _
                     el IVA(segundo) es <> del total de la factura

                    If modific <> Text10.Text Then
                        'Entra al evento
                        cmdModificar_Click

                        If Salir = 1 Then
                            Text10.SetFocus

                            Exit Sub

                        End If
                    End If
                    
                    If Text6.Text = "" Then
                        Text6.Text = "."
                    End If
                    
                    'Comando para insertar un registro
                    Set mi_comando = New ADODB.Command
                    'On Error Resume Next
                    
                    'ist181009
                    '                    Query = "INSERT INTO TParcialidades (NoParcialidad" & _
                    '                    ", NoFacturaLiga, NoPago, NoPedido, FechaParcialidad" & _
                    '                    ", TotalPagos, SubtotalParcial, IvaParcial" & _
                    '                    ", TotalParcialidad, ObservacionesParcial, Status, Factura, FechaFac)" & _
                    '                    " VALUES(" & Text1.Text & "" & _
                    '                    "," & Text2.Text & "," & Text3.Text & "" & _
                    '                    ",'" & Text4.Text & "','" & dt1.Value & "'" & _
                    '                    ",'" & Text5.Text & "'," & Text8.Text & "" & _
                    '                    "," & Text9.Text & "," & Text10.Text & "" & _
                    '                    ",'" & Text6.Text & "','Capturado'," & Factura & ",'" & FechaFac & "')"
                    
                    Query = "Execute Agregar98 "
                    Query = Query & "" & Text1.Text & ","
                    Query = Query & "" & Text2.Text & ","
                    Query = Query & "" & Text3.Text & ","
                    Query = Query & "'" & Text4.Text & "',"
                    Query = Query & "'" & Format(dt1.value, "yyyymmdd") & "',"
                    Query = Query & "'" & Text5.Text & "',"
                    Query = Query & "" & Text8.Text & ","
                    Query = Query & "" & Text9.Text & ","
                    Query = Query & "" & Text10.Text & ","
                    Query = Query & "" & Impuesto1Id & ","
                    Query = Query & "'" & Text6.Text & "',"
                    Query = Query & "'Capturado',"
                    Query = Query & "" & Factura & ","
                    Query = Query & "'" & FechaFac & "'"
                    
                    '                    mi_comando.ActiveConnection = mi_conexion
                    '                    mi_comando.CommandText = Query
                    '                    mi_comando.CommandType = adCmdText
                    '                    mi_comando.Execute registro
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    'si el pago es el 1, lo actualiza
                    If Text3.Text = 1 Then
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "Update TTotParcialidades" & _
                        '                        " SET MontoTotalParc1= " & Text10.Text & "" & _
                        '                        " WHERE NoFacturaLiga= " & Text2.Text & ""
                        
                        Query = "Execute Actualizar116 "
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text10.Text & ""
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'si el pago es el 2, lo actualiza
                    ElseIf Text3.Text = 2 Then
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "Update TTotParcialidades" & _
                        '                        " SET MontoTotalParc2= " & Text10.Text & "" & _
                        '                        " WHERE NoFacturaLiga= " & Text2.Text & ""
                        
                        Query = "Execute Actualizar117 "
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text10.Text & ""
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'si el pago es el 3, lo actualiza
                    ElseIf Text3.Text = 3 Then
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "Update TTotParcialidades" & _
                        '                        " SET MontoTotalParc3= " & Text10.Text & "" & _
                        '                        " WHERE NoFacturaLiga= " & Text2.Text & ""
                        
                        Query = "Execute Actualizar118 "
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text10.Text & ""
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                        'si el pago es el 4, lo actualiza
                    ElseIf Text3.Text = 4 Then
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "Update TTotParcialidades" & _
                        '                        " SET MontoTotalParc4= " & Text10.Text & "" & _
                        '                        " WHERE NoFacturaLiga= " & Text2.Text & ""
                        
                        Query = "Execute Actualizar119 "
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text10.Text & ""
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                        'si el pago es el 5, lo actualiza
                    ElseIf Text3.Text = 5 Then
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "Update TTotParcialidades" & _
                        '                        " SET MontoTotalParc5= " & Text10.Text & "" & _
                        '                        " WHERE NoFacturaLiga= " & Text2.Text & ""
                        
                        Query = "Execute Actualizar120 "
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text10.Text & ""
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                    End If
                    
                    If registro > 0 Then
                        MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                        cmdAgregar.Caption = "&Agregar"
                        cmdAgregar.Picture = Picture1.Picture
                        cmdAgregar.ToolTipText = "Agrega un Registro"
                        cmdAgregar.Enabled = True
                        Text1.Enabled = True
                        Text2.Enabled = True
                        Text3.Enabled = True
                        Text5.Enabled = False
                        Text6.Enabled = False
                        Text10.Enabled = False
                        Text7.Visible = False
                        Text8.Visible = False
                        Text9.Visible = False
                        Text10.Visible = False
                        dt1.Enabled = False
                        Combo5.Clear
                        LlenaCombo5
                        '                        Combo5.Enabled = False
                        Text1.Text = ""
                        Text2.Text = ""
                        Text3.Text = ""
                        Text4.Text = ""
                        Text5.Text = ""
                        Text6.Text = ""
                        Text7.Text = ""
                        Text8.Text = ""
                        Text9.Text = ""
                        Text10.Text = ""
                        dt1 = Date
                        dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                        cmdBuscar.Enabled = True
                        cmdGuardar.Enabled = False
                        cmdModificar.Enabled = False
                        cmdEliminar.Enabled = False
                        cmdCerrar.Enabled = True
                        Text1.SetFocus
                        
                    End If

                Else
                    'El total(es) de la parcialidad es mayor que el total de la factura
                    MsgBox "¡EL TOTAL DE LA PARCIALIDAD EXCEDE EL TOTAL DE LA FACTURA!" & vbCrLf & vbCrLf & Space(5) & "El total de tu factura es de: " & Format$(totalfactura, "$##,###,###,###.##") & vbCrLf & Space(5) & "El total de tus Parcialidades anteriores es de: " & Format$(sumainicial, "$##,###,###,###.##") & vbCrLf & Space(5) & "Y el total de tus parcialidades incluyendo esta es de :" & vbCrLf & Space(20) & Format(sumainicial, "$##,###,###,###.##") & " + " & Format(Text10.Text, "$##,###,###,###.##") & " = " & Format(sumafinal, "$##,###,###,###.##") & vbCrLf & vbCrLf & "Entonces tu parcialidad no debe exceder de: " & Format$(totalfactura - sumainicial, "$##,###,###,###.##"), vbCritical, "La parcialidad excede el total de la factura"
                    Text10.SetFocus
                End If
            End If
                    
            'Si el comando buscar esta editable
        ElseIf cmdBuscar.Enabled = True Then
            
            'Consulta para saber si la parcialidad no esta cancelada
            Set mi_recordset = New ADODB.Recordset
    
            'ist181009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT Status" & _
            '                  " FROM TParcialidades" & _
            '                  " WHERE NoParcialidad=" & Text1.Text & "" & _
            '                  " AND Status<>'Cancelado'"
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta582 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
            'La parcialidad no esta cancelada
            If Not mi_recordset.EOF Then
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Cosulta para saber si la parcialidad no ha sido impresa
                Set mi_recordset = New ADODB.Recordset
    
                'ist181009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT Status" & _
                '                      " FROM TParcialidades" & _
                '                      " WHERE NoParcialidad=" & Text1.Text & "" & _
                '                      " AND Status<>'Impreso'"
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta583 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                    
                'Si no ha sido impresa
                If Not mi_recordset.EOF Then
                    mi_recordset.Close
                    Set mi_recordset = Nothing
            
                    'Consulta para traer los totales de cada parcialidad
                    Set mi_recordset = New ADODB.Recordset
                    
                    'ist181009
                    '                    Query = "SELECT TotalFac, TipoDoc" & _
                    '                    " FROM TFacturas" & _
                    '                    " WHERE NoFacturaLiga = " & Text2.Text & "" & _
                    '                    " AND Status<>'Cancelado'"
                    '
                    '                    mi_recordset.ActiveConnection = mi_conexion
                    '                    mi_recordset.CursorLocation = adUseClient
                    '                    mi_recordset.CursorType = adOpenStatic
                    '                    mi_recordset.LockType = adLockOptimistic
                    '                    mi_recordset.Source = Query
                    '                    mi_recordset.Open Options:=adCmdText
                    
                    Call usersesion.Consulta("Execute Consulta584 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                    
                    Set Label31.DataSource = mi_recordset
                    Label31.DataField = "TotalFac"
                    Set Label49.DataSource = mi_recordset
                    Label49.DataField = "TipoDoc"
                    
                    totalfactura = 0
                    TotalFac = 0
                    TotalNotas = 0

                    While Not mi_recordset.EOF
                                
                        If Label49 = 1 Then
                            
                            'Dar formato a los valores de la factura total
                            TotalFac = TotalFac + Label31

                            If TotalFac <> 0 Then
                                TotalFac = Format(TotalFac, "##########.##")

                                If TotalFac = Format(TotalFac, "##########.") Then
                                    TotalFac = Format(TotalFac, "##########")
                                End If
                            End If
                            
                        ElseIf Label49 = 2 Then
                        
                            'Dar formato a los valores de la nota de credito total
                            TotalNotas = TotalNotas + (Label31 * -1)

                            If TotalNotas <> 0 Then
                                TotalNotas = Format(TotalNotas, "##########.##")

                                If TotalNotas = Format(TotalNotas, "##########.") Then
                                    TotalNotas = Format(TotalNotas, "##########")
                                End If
                            End If
                        
                        End If
                        
                        mi_recordset.MoveNext

                    Wend
                    
                    'Variable que almacena la cantidad total de las facturas ligas Capturadas
                    totalfactura = TotalFac + TotalNotas
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Dar formato a los valores de la parcialidad total
                    Set mi_recordset = New ADODB.Recordset
        
                    'ist181009
                    '                    Query = "SELECT MontoTotalParc1" & _
                    '                    ", MontoTotalParc2, MontoTotalParc3" & _
                    '                    ", MontoTotalParc4, MontoTotalParc5" & _
                    '                    " FROM TTotParcialidades" & _
                    '                    " WHERE NoFacturaLiga = " & Text2.Text & ""
                    '
                    '                    mi_recordset.ActiveConnection = mi_conexion
                    '                    mi_recordset.CursorLocation = adUseClient
                    '                    mi_recordset.CursorType = adOpenStatic
                    '                    mi_recordset.LockType = adLockOptimistic
                    '                    mi_recordset.Source = Query
                    '                    mi_recordset.Open Options:=adCmdText
                    
                    Call usersesion.Consulta("Execute Consulta585 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                    
                    Set Label25.DataSource = mi_recordset
                    Label25.DataField = "MontoTotalParc1"
                    Set Label26.DataSource = mi_recordset
                    Label26.DataField = "MontoTotalParc2"
                    Set Label27.DataSource = mi_recordset
                    Label27.DataField = "MontoTotalParc3"
                    Set Label28.DataSource = mi_recordset
                    Label28.DataField = "MontoTotalParc4"
                    Set Label30.DataSource = mi_recordset
                    Label30.DataField = "MontoTotalParc5"
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Variables de cada parcialidad
                    parcial1 = Label25
                    parcial2 = Label26
                    parcial3 = Label27
                    parcial4 = Label28
                    parcial5 = Label30
                    
                    sumainicial = 0

                    'Se suman el total de las parcialidades
                    'Si la parcialidad es <> 1
                    If Text3.Text <> 1 Then
                        sumainicial = sumainicial + parcial1
                    End If
                    
                    'Si la parcialidad es <> 2
                    If Text3.Text <> 2 Then
                        sumainicial = sumainicial + parcial2
                    End If
                    
                    'Si la parcialidad es <> 3
                    If Text3.Text <> 3 Then
                        sumainicial = sumainicial + parcial3
                    End If
                    
                    'Si la parcialidad es <> 4
                    If Text3.Text <> 4 Then
                        sumainicial = sumainicial + parcial4
                    End If

                    'Si la parcialidad es <> 5
                    If Text3.Text <> 5 Then
                        sumainicial = sumainicial + parcial5
                    End If
                    
                    'Dim suma As Double
                    
                    If Text10.Text <> 0 Then
                        sumafinal = sumainicial + Format(Text10.Text, "##########.##")
                    Else
                        sumafinal = sumainicial + 0
                    End If
                    
                    'suma = suma + Text10.Text
                    'Si la suma de las parcialidades es < o & _
                     igual al total de la factura

                    If sumafinal <= totalfactura Then
                        
                        'Variables de almacenamiento
                        modific = 0
                        primero = 0
                        segundo = 0
                        primero = Text8.Text
                        segundo = Text9.Text
                        modific = primero + segundo
                        
                        If modific <> 0 Then
                            modific = Format(modific, "##########.##")

                            If modific = Format(modific, "##########.") Then
                                modific = Format(modific, "##########")
                            End If
                        End If
                        
                        'Si la suma del subtotal1(primero) y & _
                         el IVA(segundo) es <> del total de la factura

                        If modific <> Text10.Text Then
                            cmdModificar_Click

                            If Salir = 1 Then
                                Text10.SetFocus

                                Exit Sub

                            End If
                        End If
                        
                        If Text6.Text = "" Then
                            Text6.Text = "."
                        End If
                        
                        'Comando para actualizar un registro
                        Set mi_comando = New ADODB.Command
                        'On Error Resume Next
                        
                        'ist181009
                        '                        Query = "UPDATE TParcialidades" & _
                        '                        " SET FechaParcialidad='" & dt1.Value & "'" & _
                        '                        ", NoFacturaLiga=" & Text2.Text & "" & _
                        '                        ", NoPago=" & Text3.Text & "" & _
                        '                        ", NoPedido='" & Text4.Text & "'" & _
                        '                        ", TotalPagos='" & Text5.Text & "'" & _
                        '                        ", SubtotalParcial=" & Text8.Text & "" & _
                        '                        ", IvaParcial=" & Text9.Text & "" & _
                        '                        ", TotalParcialidad=" & Text10.Text & "" & _
                        '                        ", ObservacionesParcial='" & Text6.Text & "'" & _
                        '                        ", Status='Modificado'" & _
                        '                        " WHERE NoParcialidad=" & Text1.Text & ""
                        
                        Query = "Execute Actualizar121 "
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "'" & Format(dt1.value, "yyyymmdd") & "',"
                        Query = Query & "" & Text2.Text & ","
                        Query = Query & "" & Text3.Text & ","
                        Query = Query & "'" & Text4.Text & "',"
                        Query = Query & "'" & Text5.Text & "',"
                        Query = Query & "" & Text8.Text & ","
                        Query = Query & "" & Text9.Text & ","
                        Query = Query & "" & Text10.Text & ","
                        Query = Query & "" & Impuesto1Id & ","
                        Query = Query & "'" & Text6.Text & "',"
                        Query = Query & "'Modificado'"
                        
                        '                        mi_comando.ActiveConnection = mi_conexion
                        '                        mi_comando.CommandText = Query
                        '                        mi_comando.CommandType = adCmdText
                        '                        mi_comando.Execute registro
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'si el pago es el 1, lo actualiza
                        If Text3.Text = 1 Then
                            Set mi_comando = New ADODB.Command
                            'On Error Resume Next
                            
                            'ist181009
                            '                            Query = "Update TTotParcialidades" & _
                            '                            " SET MontoTotalParc1= " & Text10.Text & "" & _
                            '                            " WHERE NoFacturaLiga= " & Text2.Text & ""
                            
                            Query = "Execute Actualizar122 "
                            Query = Query & "" & Text2.Text & ","
                            Query = Query & "" & Text10.Text & ""
                            
                            '                            mi_comando.ActiveConnection = mi_conexion
                            '                            mi_comando.CommandText = Query
                            '                            mi_comando.CommandType = adCmdText
                            '                            mi_comando.Execute registro
                            
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                            'si el pago es el 2, lo actualiza
                        ElseIf Text3.Text = 2 Then
                            Set mi_comando = New ADODB.Command
                            'On Error Resume Next
                            
                            'ist181009
                            '                            Query = "Update TTotParcialidades" & _
                            '                            " SET MontoTotalParc2= " & Text10.Text & "" & _
                            '                            " WHERE NoFacturaLiga= " & Text2.Text & ""
                            
                            Query = "Execute Actualizar123 "
                            Query = Query & "" & Text2.Text & ","
                            Query = Query & "" & Text10.Text & ""
                            
                            '                            mi_comando.ActiveConnection = mi_conexion
                            '                            mi_comando.CommandText = Query
                            '                            mi_comando.CommandType = adCmdText
                            '                            mi_comando.Execute registro
                            
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                            'si el pago es el 3, lo actualiza
                        ElseIf Text3.Text = 3 Then
                            Set mi_comando = New ADODB.Command
                            'On Error Resume Next
                            
                            'ist181009
                            '                            Query = "Update TTotParcialidades" & _
                            '                            " SET MontoTotalParc3= " & Text10.Text & "" & _
                            '                            " WHERE NoFacturaLiga= " & Text2.Text & ""
                            
                            Query = "Execute Actualizar124 "
                            Query = Query & "" & Text2.Text & ","
                            Query = Query & "" & Text10.Text & ""
                            
                            '                            mi_comando.ActiveConnection = mi_conexion
                            '                            mi_comando.CommandText = Query
                            '                            mi_comando.CommandType = adCmdText
                            '                            mi_comando.Execute registro
                            
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                            'si el pago es el 4, lo actualiza
                        ElseIf Text3.Text = 4 Then
                            Set mi_comando = New ADODB.Command
                            'On Error Resume Next
                            
                            'ist181009
                            '                            Query = "Update TTotParcialidades" & _
                            '                            " SET MontoTotalParc4= " & Text10.Text & "" & _
                            '                            " WHERE NoFacturaLiga= " & Text2.Text & ""
                            
                            Query = "Execute Actualizar125 "
                            Query = Query & "" & Text2.Text & ","
                            Query = Query & "" & Text10.Text & ""
                            
                            '                            mi_comando.ActiveConnection = mi_conexion
                            '                            mi_comando.CommandText = Query
                            '                            mi_comando.CommandType = adCmdText
                            '                            mi_comando.Execute registro
                            
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                            'si el pago es el 5, lo actualiza
                        ElseIf Text3.Text = 5 Then
                            Set mi_comando = New ADODB.Command
                            'On Error Resume Next
                            
                            'ist181009
                            '                            Query = "Update TTotParcialidades" & _
                            '                            " SET MontoTotalParc5= " & Text10.Text & "" & _
                            '                            " WHERE NoFacturaLiga= " & Text2.Text & ""
                            
                            Query = "Execute Actualizar126 "
                            Query = Query & "" & Text2.Text & ","
                            Query = Query & "" & Text10.Text & ""
                            
                            '                            mi_comando.ActiveConnection = mi_conexion
                            '                            mi_comando.CommandText = Query
                            '                            mi_comando.CommandType = adCmdText
                            '                            mi_comando.Execute registro
                            
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                        End If
                        
                        If registro > 0 Then
                            MsgBox "El registro se ha modificado", vbInformation + vbOKOnly
                            cmdBuscar.Caption = "&Buscar"
                            cmdBuscar.Picture = Picture2.Picture
                            cmdBuscar.ToolTipText = "Buscar un Registro"
                            Text1.Enabled = True
                            Text2.Enabled = True
                            Text3.Enabled = True
                            Text5.Enabled = False
                            Text6.Enabled = False
                            Text7.Visible = False
                            Text7.Visible = False
                            Text8.Visible = False
                            Text9.Visible = False
                            Text10.Visible = False
                            dt1.Enabled = False
                            Combo5.Clear
                            LlenaCombo5
                            '                            Combo5.Enabled = False
                            Label57.Visible = False
                            Label58.Visible = False
                            Text1.Text = ""
                            Text2.Text = ""
                            Text3.Text = ""
                            Text4.Text = ""
                            Text5.Text = ""
                            Text6.Text = ""
                            Text7.Text = ""
                            Text8.Text = ""
                            Text9.Text = ""
                            Text10.Text = ""
                            dt1 = Date
                            dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                            cmdAgregar.Enabled = True
                            cmdGuardar.Enabled = False
                            cmdModificar.Enabled = False
                            cmdEliminar.Enabled = False
                            cmdCerrar.Enabled = True
                            Text1.SetFocus
                        End If

                    Else
                        'El total(es) de la parcialidad es mayor que el total de la factura
                        MsgBox "¡EL TOTAL DE LA PARCIALIDAD EXCEDE EL TOTAL DE LA FACTURA!" & vbCrLf & vbCrLf & Space(5) & "El total de tu factura es de: " & Format$(totalfactura, "$##,###,###,###.##") & vbCrLf & Space(5) & "El total de tus Parcialidades anteriores es de: " & Format$(sumainicial, "$##,###,###,###.##") & vbCrLf & Space(5) & "Y el total de tus parcialidades incluyendo esta es de :" & vbCrLf & Space(20) & Format(sumainicial, "$##,###,###,###.##") & " + " & Format(Text10.Text, "$##,###,###,###.##") & " = " & Format(sumafinal, "$##,###,###,###.##") & vbCrLf & vbCrLf & "Entonces tu parcialidad no debe exceder de: " & Format$(totalfactura - sumainicial, "$##,###,###,###.##"), vbCritical, "La parcialidad excede el total de la factura"
                        Text10.SetFocus
                    End If

                Else
                    'La parcialidad ya esta impresa
                    MsgBox "La Parcialidad ya ha sido Impresa" & vbCrLf & "    ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    'Text1.Text = ""
                    'Text1.SetFocus
                End If

            Else
                'La parcialidad ya esta cancelada
                MsgBox "La Parcialidad ya ha sido Cancelada" & vbCrLf & "     ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Text1.Text = ""
                'Text1.SetFocus
            End If
        End If
    End If

End Sub

Private Sub cmdModificar_Click()
    'contraseña para modificar una parcialidad
    Salir = 0

    Dim Borra  As String

    Dim existe As Integer
            
    Do
        Borra = Trim(UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  Modificar la parcialidad.", Space(22) & "¡Uniformes Altima ! ")))
                
        'Consulta para saber si el No. Factura existe
        Set mi_recordset = New ADODB.Recordset
        
        'ist181009
        '                With mi_recordset
        '                      .ActiveConnection = mi_conexion
        '                      .CursorLocation = adUseClient
        '                      .CursorType = adOpenForwardOnly
        '                      .LockType = adLockReadOnly
        '                      .Source = "SELECT IdUsuario, IdPassword" & _
        '                      " FROM TUsuario" & _
        '                      " WHERE IdPassword='" & Borra & "'"
        '                      .Open Options:=adCmdText
        '                End With
                
        Call usersesion.Consulta("Execute Consulta586 '" & Borra & "'", mi_conexion, mi_recordset, False, False)
                
        existe = 0
        existe = mi_recordset.RecordCount
                
        If mi_recordset.EOF Then
            MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
            mi_recordset.Close
            Set mi_recordset = Nothing
            Salir = 1
        End If

    Loop Until Trim(Borra) = "" Or existe > 0
        
    If Trim(Borra) = "" Then
        MsgBox "Se ha cancelado la acción para Anular o Cancelar.", vbExclamation, "Uniformes Altima"
        Salir = 1
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
                
        Dim sumainicial  As Double, sumafinal As Double

        Dim parcial1     As Double

        Dim parcial2     As Double

        Dim parcial3     As Double

        Dim parcial4     As Double

        Dim parcial5     As Double

        Dim totalfactura As Double

        Dim TotalFac     As Double

        Dim TotalNotas   As Double
                
        'Consulta para traer los totales de cada parcialidad
        Set mi_recordset = New ADODB.Recordset
                
        'ist181009
        '                Query = "SELECT TotalFac, TipoDoc" & _
        '                " FROM TFacturas" & _
        '                " WHERE NoFacturaLiga = " & Text2.Text & "" & _
        '                " AND Status<>'Cancelado'"
        '
        '                mi_recordset.ActiveConnection = mi_conexion
        '                mi_recordset.CursorLocation = adUseClient
        '                mi_recordset.CursorType = adOpenStatic
        '                mi_recordset.LockType = adLockOptimistic
        '                mi_recordset.Source = Query
        '                mi_recordset.Open Options:=adCmdText
                
        Call usersesion.Consulta("Execute Consulta587 " & Text2.Text, mi_conexion, mi_recordset, False, False)
                
        Set Label45.DataSource = mi_recordset
        Label45.DataField = "TotalFac"
        Set Label50.DataSource = mi_recordset
        Label50.DataField = "TipoDoc"
                
        totalfactura = 0
        TotalFac = 0
        TotalNotas = 0

        While Not mi_recordset.EOF
                            
            If Label50 = 1 Then
                        
                'Dar formato a los valores de la factura total
                TotalFac = TotalFac + Label45

                If TotalFac <> 0 Then
                    TotalFac = Format(TotalFac, "##########.##")

                    If TotalFac = Format(TotalFac, "##########.") Then
                        TotalFac = Format(TotalFac, "##########")
                    End If
                End If
                        
            ElseIf Label50 = 2 Then
                    
                'Dar formato a los valores de la nota de credito total
                TotalNotas = TotalNotas + (Label45 * -1)

                If TotalNotas <> 0 Then
                    TotalNotas = Format(TotalNotas, "##########.##")

                    If TotalNotas = Format(TotalNotas, "##########.") Then
                        TotalNotas = Format(TotalNotas, "##########")
                    End If
                End If
                    
            End If
                    
            mi_recordset.MoveNext

        Wend
                
        'Variable que almacena la cantidad total de las facturas ligas Capturadas
        totalfactura = TotalFac + TotalNotas
                
        mi_recordset.Close
        Set mi_recordset = Nothing
                
        'Consulta para traer los totales de cada parcialidad
        'Dar formato a los valores de la parcialidad total
        Set mi_recordset = New ADODB.Recordset
        
        'ist181009
        '                Query = "SELECT MontoTotalParc1" & _
        '                ", MontoTotalParc2, MontoTotalParc3" & _
        '                ", MontoTotalParc4, MontoTotalParc5" & _
        '                " FROM TTotParcialidades" & _
        '                " WHERE NoFacturaLiga = " & Text2.Text & ""
        '
        '                mi_recordset.ActiveConnection = mi_conexion
        '                mi_recordset.CursorLocation = adUseClient
        '                mi_recordset.CursorType = adOpenStatic
        '                mi_recordset.LockType = adLockOptimistic
        '                mi_recordset.Source = Query
        '                mi_recordset.Open Options:=adCmdText
                
        Call usersesion.Consulta("Execute Consulta588 " & Text2.Text, mi_conexion, mi_recordset, False, False)
        
        Set Label40.DataSource = mi_recordset
        Label40.DataField = "MontoTotalParc1"
        Set Label41.DataSource = mi_recordset
        Label41.DataField = "MontoTotalParc2"
        Set Label42.DataSource = mi_recordset
        Label42.DataField = "MontoTotalParc3"
        Set Label43.DataSource = mi_recordset
        Label43.DataField = "MontoTotalParc4"
        Set Label44.DataSource = mi_recordset
        Label44.DataField = "MontoTotalParc5"
                
        mi_recordset.Close
        Set mi_recordset = Nothing
                
        'Variables de cada parcialidad
        parcial1 = Label40
        parcial2 = Label41
        parcial3 = Label42
        parcial4 = Label43
        parcial5 = Label44
                
        sumainicial = 0

        'Se suman el total de las parcialidades
        'Si la parcialidad es <> 1
        If Text3.Text <> 1 Then
            sumainicial = sumainicial + parcial1
        End If
                
        'Si la parcialidad es <> 2
        If Text3.Text <> 2 Then
            sumainicial = sumainicial + parcial2
        End If
                
        'Si la parcialidad es <> 3
        If Text3.Text <> 3 Then
            sumainicial = sumainicial + parcial3
        End If
                
        'Si la parcialidad es <> 4
        If Text3.Text <> 4 Then
            sumainicial = sumainicial + parcial4
        End If
                
        'Si la parcialidad es <> 5
        If Text3.Text <> 5 Then
            sumainicial = sumainicial + parcial5
        End If
                
        Dim SubT As Double

        Dim IvaT As Double

        Dim tott As Double

        'Se da formato al total de la parcialidad
        If Text10.Text <> 0 Then
            tott = Format(Text10.Text, "##########.##")

            If tott = Format(tott, "##########.") Then
                tott = Format(tott, "##########")
            End If

        Else
            tott = 0
        End If
                
        'Se saca el subtotal1
                
        Set rst1 = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, rst1, False, False)
    
        PorIVA = 0

        If Not rst1.EOF Then
            PorIVA = rst1.Fields("Porcentaje")
        End If
        
        rst1.Close
        Set rst1 = Nothing
                
        If PorIVA = 0 Then
            SubT = tott
        Else
            'SubT = tott / Val("1." & Trim(Str(Int(Abs(PorIVA)))))
            SubT = tott / ((PorIVA / 100) + 1)
        End If
                
        'SubT = tott / 1.15
        If SubT <> 0 Then
            SubT = Format(SubT, "##########.##")

            If SubT = Format(SubT, "##########.") Then
                SubT = Format(SubT, "##########")
            End If
        End If
                
        'Se saca el IVA
        IvaT = tott - SubT

        If IvaT <> 0 Then
            IvaT = Format(IvaT, "##########.##")

            If IvaT = Format(IvaT, "##########.") Then
                IvaT = Format(IvaT, "##########")
            End If
        End If
                
        'se suma el total de las parcialidades + el total a modificar
        sumafinal = sumainicial + tott
                
        'Si la suma es mayor al total del pedido
        If sumainicial > totalfactura Then
            'El total(es) de la parcialidad es mayor que el total de la factura
            MsgBox "¡EL TOTAL DE LA PARCIALIDAD EXCEDE EL TOTAL DE LA FACTURA!" & vbCrLf & vbCrLf & Space(5) & "El total de tu factura es de: " & Format$(totalfactura, "$##,###,###,###.##") & vbCrLf & Space(5) & "El total de tus Parcialidades anteriores es de: " & Format$(sumainicial, "$##,###,###,###.##") & vbCrLf & Space(5) & "Y el total de tus parcialidades incluyendo esta es de :" & vbCrLf & Space(20) & Format(sumainicial, "$##,###,###,###.##") & " + " & Format(tott, "$##,###,###,###.##") & " = " & Format(sumafinal, "$##,###,###,###.##") & vbCrLf & vbCrLf & "Entonces tu parcialidad no debe exceder de: " & Format$(totalfactura - sumainicial, "$##,###,###,###.##"), vbCritical, "No se puede Modificar esta parcialidad"
            Text10.SetFocus
            Salir = 1
            'Exit Sub
        Else
            'Si no excede el total de la factura, entonces & _
             se asigna las variable a los texts correspondientes
            Text8.Text = SubT
            Text9.Text = IvaT
            Text10.Text = tott
        End If
    End If
        
End Sub

Private Sub cmdEliminar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce un numero de Factura a Anular", vbExclamation + vbOKOnly
        Text1.SetFocus
    Else

        If MsgBox("¿Esta seguro que desea Anular o Cancelar la Parcialidad?" & vbCrLf & "Despues de esto no podra cambiar el Status de la Parcialidad.", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            
            'Consulta para saber si la parcialidad no esta cancelada
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta589 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
            'La parcialidad no esta cancelada
            If Not mi_recordset.EOF Then
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Contraseña para poder Cancelar una parcialidad
                Dim Borra  As String, comentario As String

                Dim existe As Integer
                
                Do
                    Borra = Trim(UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  Anular o Cancelar.", Space(22) & "¡Uniformes Altima ! ")))
                    
                    'Consulta para saber si el No. Factura existe
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta590 '" & Borra & "'", mi_conexion, mi_recordset, False, False)
                    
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
                    
                    comentario = "Esta Parcialidad fue Cancelada por: " & comentario & " en fecha y hora: " & Date & " " & Time
                
                    'Consulta para saber el ultimo No de pago que se introdujo con referente al NoFacturaLiga
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta591 " & Text2.Text, mi_conexion, mi_recordset, False, False)
            
                    'Si la parcialidad que se va a Cancelar es la ultima que se capturo
                    If Text3.Text = mi_recordset("PAGO").value Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    
                        'La parcialidad se cancela
                        'Comando que actualiza un registro
                        On Error Resume Next
                        
                        Query = "Execute Actualizar127 "
                        Query = Query & "" & Text1 & ","
                        Query = Query & "'Cancelado',"
                        Query = Query & "'" & comentario & "'"
                        
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'Pone en cero el numero de pago en la tabla TTotParcialidades
                        
                        If Text3 = 1 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar128 "
                            Query = Query & "" & Text2 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Text3 = 2 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar129 "
                            Query = Query & "" & Text2 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Text3 = 3 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar130 "
                            Query = Query & "" & Text2 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Text3 = 4 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar131 "
                            Query = Query & "" & Text2 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        ElseIf Text3 = 5 Then

                            On Error Resume Next
                            
                            Query = "Execute Actualizar132 "
                            Query = Query & "" & Text2 & ","
                            Query = Query & "0"
                            
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        End If
                        
                        If registro > 0 Then
                            MsgBox "El registro ha sido Anulado o Cancelado", vbInformation + vbOKOnly
                            cmdBuscar.Caption = "&Buscar"
                            cmdBuscar.Picture = Picture2.Picture
                            cmdBuscar.ToolTipText = "Buscar un Registro"
                            Text1.Enabled = True
                            Text2.Enabled = True
                            Text3.Enabled = True
                            Text5.Enabled = False
                            Text6.Enabled = False
                            Text7.Visible = False
                            Text7.Visible = False
                            Text8.Visible = False
                            Text9.Visible = False
                            Text10.Visible = False
                            dt1.Enabled = False
                            Combo5.Clear
                            LlenaCombo5
                            '                            Combo5.Enabled = False
                            Label57.Visible = False
                            Label58.Visible = False
                            Text1.Text = ""
                            Text2.Text = ""
                            Text3.Text = ""
                            Text4.Text = ""
                            Text5.Text = ""
                            Text6.Text = ""
                            Text7.Text = ""
                            Text8.Text = ""
                            Text9.Text = ""
                            Text10.Text = ""
                            dt1 = Date
                            dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
                            cmdAgregar.Enabled = True
                            cmdGuardar.Enabled = False
                            cmdModificar.Enabled = False
                            cmdEliminar.Enabled = False
                            cmdCerrar.Enabled = True
                            Text1.SetFocus
                        End If

                    Else
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        MsgBox "No se puede Cancelar la parcialidad," & vbCrLf & "ya que no es la ultima parcialidad que se introdujo", vbCritical, "Uniformes Altima"
                    End If
                End If

            Else
                'La parcialidad ya esta cancelada
                MsgBox "La Parcialidad ya ha sido Cancelada" & vbCrLf & "     ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Text1.Text = ""
                'Text1.SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub
    
Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub
    
Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 49 And KeyAscii <= 53 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 49 And KeyAscii <= 53 Or KeyAscii = 47 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub dt1_Change()
    dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub dt1_Click()
    dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub dt1_Validate(Cancel As Boolean)
    dt1.ToolTipText = "La Fecha de Parcialidad es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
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

