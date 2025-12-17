VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatArticulos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catàlogo de Artìculos"
   ClientHeight    =   6405
   ClientLeft      =   5040
   ClientTop       =   2430
   ClientWidth     =   14175
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   14175
   Begin VB.Frame Frame4 
      Height          =   4155
      Left            =   120
      TabIndex        =   8
      Top             =   1140
      Width           =   5775
      Begin VB.Frame Frame1 
         Caption         =   " Unidad de Medida "
         Height          =   1575
         Left            =   180
         TabIndex        =   19
         Top             =   1980
         Width           =   2535
         Begin VB.TextBox T4 
            Height          =   285
            Index           =   0
            Left            =   1020
            MaxLength       =   10
            TabIndex        =   22
            Top             =   360
            Width           =   1335
         End
         Begin VB.TextBox T4 
            Height          =   285
            Index           =   1
            Left            =   1020
            MaxLength       =   10
            TabIndex        =   21
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox T4 
            Height          =   285
            Index           =   2
            Left            =   1020
            MaxLength       =   10
            TabIndex        =   20
            Top             =   1080
            Width           =   1335
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":0000
            TabIndex        =   23
            Top             =   420
            Width           =   735
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":006A
            TabIndex        =   24
            Top             =   780
            Width           =   735
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":00D6
            TabIndex        =   25
            Top             =   1140
            Width           =   735
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   " Unidad de Conversión "
         Height          =   1575
         Left            =   3060
         TabIndex        =   12
         Top             =   1980
         Width           =   2535
         Begin PVCurrencyLib.PVCurrency T5 
            Height          =   285
            Index           =   2
            Left            =   1020
            TabIndex        =   15
            Top             =   1080
            Width           =   1335
            _Version        =   524288
            _ExtentX        =   2355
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
         Begin PVCurrencyLib.PVCurrency T5 
            Height          =   285
            Index           =   1
            Left            =   1020
            TabIndex        =   14
            Top             =   720
            Width           =   1335
            _Version        =   524288
            _ExtentX        =   2355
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
         Begin PVCurrencyLib.PVCurrency T5 
            Height          =   285
            Index           =   0
            Left            =   1020
            TabIndex        =   13
            Top             =   360
            Width           =   1335
            _Version        =   524288
            _ExtentX        =   2355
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
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":013E
            TabIndex        =   16
            Top             =   420
            Width           =   735
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":01A8
            TabIndex        =   17
            Top             =   780
            Width           =   735
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
            Height          =   255
            Left            =   180
            OleObjectBlob   =   "CatArticulos.frx":0214
            TabIndex        =   18
            Top             =   1140
            Width           =   735
         End
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Requiere surtirse por pedido"
         Height          =   195
         Left            =   300
         TabIndex        =   11
         Top             =   3780
         Width           =   2715
      End
      Begin VB.Frame Frame3 
         Caption         =   "Almacenes Asignados"
         Height          =   1605
         Left            =   180
         TabIndex        =   9
         Top             =   240
         Width           =   5385
         Begin VB.ListBox lstAlmacenes 
            Height          =   1185
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   10
            Top             =   240
            Width           =   5115
         End
      End
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1320
      MaxLength       =   100
      TabIndex        =   2
      Top             =   660
      Width           =   4575
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CatArticulos.frx":027C
      Left            =   4080
      List            =   "CatArticulos.frx":027E
      TabIndex        =   1
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   11
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3180
      MouseIcon       =   "CatArticulos.frx":0280
      MousePointer    =   99  'Custom
      Picture         =   "CatArticulos.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5520
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2010
      MouseIcon       =   "CatArticulos.frx":1254
      MousePointer    =   99  'Custom
      Picture         =   "CatArticulos.frx":155E
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5520
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   720
      OleObjectBlob   =   "CatArticulos.frx":2228
      Top             =   5580
   End
   Begin VB.Frame FrameTelas 
      Caption         =   " Informaciòn Tela "
      Height          =   6075
      Left            =   6240
      TabIndex        =   26
      Top             =   180
      Width           =   7800
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   0
         Left            =   1200
         TabIndex        =   36
         Top             =   5640
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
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
         Left            =   3960
         TabIndex        =   35
         Top             =   5640
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   2
         Left            =   6300
         TabIndex        =   34
         Top             =   5640
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   7
         Left            =   1500
         MaxLength       =   15
         TabIndex        =   58
         Top             =   2220
         Width           =   3315
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   0
         Left            =   1500
         MaxLength       =   100
         TabIndex        =   48
         Top             =   960
         Width           =   3315
      End
      Begin VB.TextBox T3 
         Height          =   1935
         Index           =   5
         Left            =   180
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   33
         Top             =   3600
         Width           =   7455
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   1
         Left            =   1500
         MaxLength       =   5
         TabIndex        =   32
         Top             =   1380
         Width           =   3315
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   2
         Left            =   1500
         MaxLength       =   15
         TabIndex        =   31
         Top             =   1800
         Width           =   3315
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   3
         Left            =   1500
         MaxLength       =   30
         TabIndex        =   30
         Top             =   2640
         Width           =   3315
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   4
         Left            =   1500
         MaxLength       =   15
         TabIndex        =   29
         Top             =   3060
         Width           =   3315
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   2
         ItemData        =   "CatArticulos.frx":245C
         Left            =   4800
         List            =   "CatArticulos.frx":245E
         TabIndex        =   28
         Top             =   360
         Width           =   2895
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   1
         ItemData        =   "CatArticulos.frx":2460
         Left            =   720
         List            =   "CatArticulos.frx":2462
         TabIndex        =   27
         Top             =   360
         Width           =   2895
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":2464
         TabIndex        =   37
         Top             =   5700
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   2700
         OleObjectBlob   =   "CatArticulos.frx":24D6
         TabIndex        =   38
         Top             =   5700
         Width           =   1275
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   5460
         OleObjectBlob   =   "CatArticulos.frx":2550
         TabIndex        =   39
         Top             =   5700
         Width           =   795
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":25C2
         TabIndex        =   49
         Top             =   420
         Width           =   495
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":262A
         TabIndex        =   50
         Top             =   1020
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel15 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":269E
         TabIndex        =   51
         Top             =   1440
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel16 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":2710
         TabIndex        =   52
         Top             =   1860
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel17 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":2786
         TabIndex        =   53
         Top             =   2700
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel18 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":27EE
         TabIndex        =   54
         Top             =   3120
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel19 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":2864
         TabIndex        =   55
         Top             =   3420
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel20 
         Height          =   435
         Left            =   3780
         OleObjectBlob   =   "CatArticulos.frx":28DA
         TabIndex        =   56
         Top             =   300
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel22 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":295E
         TabIndex        =   59
         Top             =   2280
         Width           =   1275
      End
   End
   Begin VB.Frame FrameForros 
      Caption         =   " Informaciòn Forro "
      Height          =   6075
      Left            =   6240
      TabIndex        =   40
      Top             =   180
      Width           =   7815
      Begin PVCurrencyLib.PVCurrency T6 
         Height          =   285
         Index           =   0
         Left            =   1200
         TabIndex        =   44
         Top             =   780
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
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
      Begin PVCurrencyLib.PVCurrency T6 
         Height          =   285
         Index           =   1
         Left            =   3960
         TabIndex        =   43
         Top             =   780
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin PVCurrencyLib.PVCurrency T6 
         Height          =   285
         Index           =   2
         Left            =   6300
         TabIndex        =   42
         Top             =   780
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin VB.TextBox T3 
         Height          =   285
         Index           =   6
         Left            =   1200
         MaxLength       =   100
         TabIndex        =   41
         Top             =   360
         Width           =   3315
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":29DE
         TabIndex        =   45
         Top             =   840
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   2700
         OleObjectBlob   =   "CatArticulos.frx":2A52
         TabIndex        =   46
         Top             =   840
         Width           =   1275
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   255
         Left            =   5460
         OleObjectBlob   =   "CatArticulos.frx":2ACC
         TabIndex        =   47
         Top             =   840
         Width           =   795
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel21 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatArticulos.frx":2B3E
         TabIndex        =   57
         Top             =   420
         Width           =   975
      End
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   1125
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Familia Artículo"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2880
      TabIndex        =   6
      Top             =   300
      Width           =   1080
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Artículo"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   5
      Top             =   300
      Width           =   1125
   End
End
Attribute VB_Name = "CatArticulos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatArticulos
' Desarrollador ------ : Lic. Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un artículo de la lista de artículos.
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

Dim usersesion        As New Procesos

Dim mi_conexion       As ADODB.Connection

Dim mi_recordset      As ADODB.Recordset

Dim Query             As String

Dim mi_comando        As Command

Dim Error             As Boolean

Dim registro          As Integer

Dim xConta            As Integer

Dim XEmpresaId        As Integer

Dim vFamArticuloId    As Integer

Dim vForroId          As Integer

Dim vFamComposicionId As Integer

Dim xTamañoOriginal As Integer

Dim xTamañoConControles As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Familia Artículo
        vFamArticuloId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
        'OtrosControles vFamArticuloId
    ElseIf Index = 1 Then 'Forro
        vForroId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 2 Then 'Familia Composición
        vFamComposicionId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If
    
End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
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
End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 0

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 1

                    If T4(0).Enabled Then
                        T4(0).SetFocus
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

                Case 0 To 1
                    T2(Index + 1).SetFocus

                Case 2

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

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

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 4

                    If T3(Index + 1).Enabled Then
                        T3(Index + 1).SetFocus
                    End If

                Case 5

                    If T2(0).Enabled Then
                        T2(0).SetFocus
                    End If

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

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 1

                    If T4(Index + 1).Enabled Then
                        T4(Index + 1).SetFocus
                    End If

                Case 2

                    If T5(0).Enabled Then
                        T5(0).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub T5_GotFocus(Index As Integer)

    With T5(Index)
        .SetSelection 0, Len(T5(Index).Text)
        '.SelStart = Len(.Text)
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

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 1
                    T5(Index + 1).SetFocus

                Case 2

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub T6_GotFocus(Index As Integer)

    With T6(Index)
        .SetSelection 0, Len(T6(Index).Text)
        '.SelStart = Len(.Text)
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

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 1
                    T6(Index + 1).SetFocus

                Case 2

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oDatosCatalogo.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo
    End Select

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
    Controles1 False 'Controles Principales
    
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
  
    Set CatArticulos = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    xTamañoOriginal = 6100
    xTamañoConControles = 14265
    CatArticulos.Width = xTamañoOriginal
    FrameTelas.Visible = False
    FrameForros.Visible = False
  
    vFamArticuloId = 0
    vForroId = 0
    vFamComposicionId = 0
  
    Check1.value = 0
    Call LlenaAlmacenes
  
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

    For xConta = T4.LBound To T4.UBound
        T4(xConta).Text = ""
    Next

    For xConta = T5.LBound To T5.UBound
        T5(xConta).Text = ""
    Next

    For xConta = T6.LBound To T6.UBound
        T6(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    Check1.Enabled = Activar
  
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

    For xConta = T4.LBound To T4.UBound
        T4(xConta).Enabled = Activar
        T4(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T4(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
  
    For xConta = T5.LBound To T5.UBound
        T5(xConta).Enabled = Activar
        T5(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T5(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
  
    For xConta = T6.LBound To T6.UBound
        T6(xConta).Enabled = Activar
        T6(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T6(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
  
    T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Familia Artículo
        vFamArticuloId = 0
        xQuery = "Execute ComboFamArticulos"
    ElseIf pIndice = 1 Then 'Forro
        vForroId = 0
        xQuery = "Execute ComboForros"
    ElseIf pIndice = 2 Then 'Familia Composición
        vFamComposicionId = 0
        xQuery = "Execute ComboFamComposicionTelas"
    End If
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Nuevo()
    'OtrosControles 0
    Controles1 True
    
    'Familia Artículo
    
    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"
    
    'Forros
    
    LlenaCombo1 1
    Combo1(1).Text = "Sin Definir"
    
    'Familia Composición
    
    LlenaCombo1 2
    Combo1(2).Text = "Sin Definir"
    
    Check1.value = 0
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = 0
    Next
    
    For xConta = T3.LBound To T3.UBound
        T3(xConta).Text = ""
    Next
    
    For xConta = T4.LBound To T4.UBound
        T4(xConta).Text = ""
    Next
    
    For xConta = T5.LBound To T5.UBound
        T5(xConta).Text = 0
    Next
    
    For xConta = T6.LBound To T6.UBound
        T6(xConta).Text = 0
    Next
    
    If T1(0).Enabled Then
        T1(0).SetFocus
    End If

End Sub

Private Sub guardar()

    Dim vnArticuloId As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarArticulo "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(2).Text) & "',"
        xQuery = xQuery & "" & Trim(T5(0).value) & ","
        xQuery = xQuery & "" & Trim(T5(1).value) & ","
        xQuery = xQuery & "" & Trim(T5(2).value) & ","
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "" & vFamArticuloId & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ","

        'Telas
        
        xQuery = xQuery & "'" & Trim(T3(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(7).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(4).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(5).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "" & vForroId & ","
        xQuery = xQuery & "" & vFamComposicionId & ","
        
        'Forros
        
        xQuery = xQuery & "'" & Trim(T3(6).Text) & "',"
        xQuery = xQuery & "" & Trim(T6(0).value) & ","
        xQuery = xQuery & "" & Trim(T6(1).value) & ","
        xQuery = xQuery & "" & Trim(T6(2).value) & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        vnArticuloId = registro
        
        If registro > 0 Then
            Call GuardaMultialmacenes(vnArticuloId)
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarArticulo "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(2).Text) & "',"
        xQuery = xQuery & "" & Trim(T5(0).value) & ","
        xQuery = xQuery & "" & Trim(T5(1).value) & ","
        xQuery = xQuery & "" & Trim(T5(2).value) & ","
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "" & vFamArticuloId & ","
        xQuery = xQuery & "" & oUsuario.UsuarioId & ","
        
        'Telas
        
        xQuery = xQuery & "'" & Trim(T3(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(7).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(4).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(5).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "" & vForroId & ","
        xQuery = xQuery & "" & vFamComposicionId & ","
        
        'Forros
        
        xQuery = xQuery & "'" & Trim(T3(6).Text) & "',"
        xQuery = xQuery & "" & Trim(T6(0).value) & ","
        xQuery = xQuery & "" & Trim(T6(1).value) & ","
        xQuery = xQuery & "" & Trim(T6(2).value) & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        vnArticuloId = oDatosCatalogo.RegistroId
        
        If registro > 0 Then
            Call GuardaMultialmacenes(vnArticuloId)
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    Dim vnCont         As Integer

    Dim vnTotal        As Integer
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    vnTotal = 0
    
    For vnCont = 0 To lstAlmacenes.ListCount - 1

        If lstAlmacenes.Selected(vnCont) Then vnTotal = vnTotal + 1
    Next vnCont
    
    If vnTotal = 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Almacenes Asignados"
    ElseIf Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave Artículo"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If
        
    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Artículo"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If
        
    ElseIf Not IsNumeric(Trim(T5(0).Text)) Then
        T5(0).Text = 0
        
    ElseIf Not IsNumeric(Trim(T5(1).Text)) Then
        T5(1).Text = 0
        
    ElseIf Not IsNumeric(Trim(T5(2).Text)) Then
        T5(2).Text = 0
        
    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Familia Artículo"
        Combo1(0).SetFocus
        
        'Validacion para los campos del catálogo de forros
    
        '    ElseIf FrameForros.Visible And Len(Trim(T3(6).Text)) <= 0 Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Composición Forro"
        
    ElseIf FrameForros.Visible And (Not IsNumeric(Trim(T6(0).Text))) Then
        T6(0).Text = 0
        
    ElseIf FrameForros.Visible And (Not IsNumeric(Trim(T6(1).Text))) Then
        T6(1).Text = 0
        
    ElseIf FrameForros.Visible And (Not IsNumeric(Trim(T6(2).Text))) Then
        T6(2).Text = 0
        
        'Validacion para los campos del catálogo de telas
    
        '    ElseIf FrameTelas.Visible And Len(Trim(T3(0).Text)) <= 0 Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Composición Tela"
    
    ElseIf FrameTelas.Visible And (Not IsNumeric(Trim(T2(0).Text))) Then
        T2(0).Text = 0
        
    ElseIf FrameTelas.Visible And (Not IsNumeric(Trim(T2(1).Text))) Then
        T2(1).Text = 0
        
    ElseIf FrameTelas.Visible And (Not IsNumeric(Trim(T2(2).Text))) Then
        T2(2).Text = 0
        
        '    ElseIf FrameTelas.Visible = True And (Len(Trim(Combo1(1).Text)) <= 0 Or LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Forro"
        '        If FrameTelas.Visible Then
        '            Combo1(1).SetFocus
        '        End If
        
        '    ElseIf FrameTelas.Visible = True And (Len(Trim(Combo1(2).Text)) <= 0 Or LCase(Trim(Combo1(2).Text)) = "sin definir") Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Familia Composición"
        '        If FrameTelas.Visible Then
        '            Combo1(2).SetFocus
        '        End If
        
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pArticuloId As Integer, pCveArticulo As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaArticulo " & pArticuloId & ",'" & pCveArticulo & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de artículo"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaCombo1 0 'Familia Artículo
    LlenaCombo1 1 'Forros
    LlenaCombo1 2 'Familia Composición
    
    Error = False
    Call usersesion.Consulta("Execute BuscarArticulo " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            'Informaciòn para el catálogo de artículos
            
            Combo1(0).Text = .Fields("DescripcionFamArticulo")
            vFamArticuloId = .Fields("FamArticuloId")
            Check1.value = IIf(.Fields("SurtirXPedido") = "S", 1, 0)
            T1(0).Text = .Fields("CveArticulo")
            T1(1).Text = .Fields("Descripcion")
            T4(0).Text = .Fields("UMCompra")
            T4(1).Text = .Fields("UMAlmacen")
            T4(2).Text = .Fields("UMVenta")
            T5(0).Text = .Fields("UCCompra")
            T5(1).Text = .Fields("UCAlmacen")
            T5(2).Text = .Fields("UCVenta")
            
            'Informaciòn para el catálogo de forros
            
            T3(6).Text = .Fields("ComForr")
            T6(0).Text = .Fields("AnchoForr")
            T6(1).Text = .Fields("CosPromForr")
            T6(2).Text = .Fields("ExistenForr")
            
            'Informaciòn para el catálogo de telas
            
            Combo1(1).Text = .Fields("DescripcionForro")
            vForroId = .Fields("ForroId")
            Combo1(2).Text = .Fields("DescripcionFamComposicion")
            vFamComposicionId = .Fields("FamComposicionId")
            
            T3(0).Text = .Fields("Composi")
            T3(1).Text = .Fields("LinTela")
            T3(2).Text = .Fields("CveHilo")
            T3(7).Text = .Fields("CveHiloContraste")
            T3(3).Text = .Fields("ColorVentas")
            T3(4).Text = .Fields("CveCierre")
            T3(5).Text = .Fields("Indicaciones")
            
            T2(0).Text = .Fields("Ancho")
            T2(1).Text = .Fields("CosProm")
            T2(2).Text = .Fields("Existen")
        End If

    End With
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Call CargaAlmacenes(oDatosCatalogo.RegistroId)
    'OtrosControles vFamArticuloId
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de eliminar el artículo ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarArticulo " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado el artículo", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub GuardaMultialmacenes(pArticuloId As Integer)

    Dim vsQuery As String

    Dim vnCont  As Integer
  
    vsQuery = "Exec EliminarArticuloMultialmacen " & pArticuloId
  
    Call usersesion.EliminarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
  
    For vnCont = 0 To lstAlmacenes.ListCount - 1

        If lstAlmacenes.Selected(vnCont) Then
            vsQuery = "Exec AgregarArticuloMultialmacen " & pArticuloId & ", " & lstAlmacenes.ItemData(vnCont)
            Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
        End If

    Next vnCont

End Sub

Private Sub LlenaAlmacenes()

    Dim vsQuery As String
  
    vsQuery = "Exec ComboAlmacenes"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    Do While Not mi_recordset.EOF
        lstAlmacenes.AddItem (mi_recordset.Fields("Descripcion"))
        lstAlmacenes.ItemData(lstAlmacenes.NewIndex) = mi_recordset.Fields("CampoId")
        mi_recordset.MoveNext
    Loop
  
    mi_recordset.Close
    Set mi_recordset = Nothing
  
End Sub

Private Sub CargaAlmacenes(pArticuloId As Integer)

    Dim vnCont  As Integer

    Dim vsQuery As String
  
    vsQuery = "Exec ConsultaArticuloMultialmacen " & pArticuloId
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    Do While Not mi_recordset.EOF

        For vnCont = 0 To lstAlmacenes.ListCount - 1

            If lstAlmacenes.ItemData(vnCont) = mi_recordset.Fields("AlmacenId") Then
                lstAlmacenes.Selected(vnCont) = True
            End If

        Next vnCont

        mi_recordset.MoveNext
    Loop
  
End Sub

Private Sub OtrosControles(pvFamArticuloId As Integer)

    If pvFamArticuloId = 1 Then 'Forros
        CatArticulos.Width = xTamañoConControles
        FrameTelas.Visible = False
        FrameForros.Visible = True
    
    ElseIf pvFamArticuloId = 2 Then 'Telas
        CatArticulos.Width = xTamañoConControles
        FrameTelas.Visible = True
        FrameForros.Visible = False
    
    Else
        CatArticulos.Width = xTamañoOriginal
        FrameTelas.Visible = False
        FrameForros.Visible = False
        
    End If

End Sub

