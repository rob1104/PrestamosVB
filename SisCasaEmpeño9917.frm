VERSION 5.00
Begin VB.Form MBAbonoCapital 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Abono a Capital"
   ClientHeight    =   5340
   ClientLeft      =   6000
   ClientTop       =   885
   ClientWidth     =   5745
   Icon            =   "SisCasaEmpeño9917.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   5745
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   5295
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5715
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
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
         Index           =   0
         Left            =   1560
         TabIndex        =   0
         Top             =   900
         Width           =   1575
      End
      Begin VB.ComboBox Vencimiento 
         Height          =   315
         Index           =   0
         Left            =   1560
         TabIndex        =   1
         Top             =   1260
         Width           =   1215
      End
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1320
         TabIndex        =   3
         Top             =   4680
         Width           =   1095
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   180
         TabIndex        =   2
         Top             =   4680
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   1620
         Picture         =   "SisCasaEmpeño9917.frx":030A
         Top             =   180
         Width           =   2475
      End
      Begin VB.Label LPrestamo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   19
         Top             =   2220
         Width           =   2595
      End
      Begin VB.Label Label1 
         Caption         =   "Importe a Abonar:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   960
         Width           =   2475
      End
      Begin VB.Label Label18 
         Caption         =   "Valor del Préstamo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   17
         Top             =   2280
         Width           =   2715
      End
      Begin VB.Label Total 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   12
         Top             =   4140
         Width           =   2595
      End
      Begin VB.Label Comision 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   11
         Top             =   3180
         Width           =   2595
      End
      Begin VB.Label ValorComercial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   10
         Top             =   2700
         Width           =   2595
      End
      Begin VB.Label Comisiones 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   9
         Top             =   3660
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Vencimiento a:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   8
         Top             =   1320
         Width           =   2235
      End
      Begin VB.Label TFechaVencimiento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   6
         Top             =   1740
         Width           =   2595
      End
      Begin VB.Label VDias 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   2880
         TabIndex        =   5
         Top             =   1320
         Width           =   915
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha de Vencimiento:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   2
         Left            =   180
         TabIndex        =   7
         Top             =   1800
         Width           =   3255
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   16
         Top             =   2760
         Width           =   2895
      End
      Begin VB.Label Label20 
         Caption         =   "% de Comisión:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   15
         Top             =   3240
         Width           =   3015
      End
      Begin VB.Label Label22 
         Caption         =   "Comisiones:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   14
         Top             =   3720
         Width           =   2955
      End
      Begin VB.Label Label10 
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   13
         Top             =   4200
         Width           =   2835
      End
   End
End
Attribute VB_Name = "MBAbonoCapital"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBAbonoCapital
'   ARCHIVO     : SisCasaEmpeño9917.frm
'   FUNCION     : OPCIONES: BOLETAS: ABONO A CAPITAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VComision As Double
Dim VComisionOriginal As Double
Dim VAvaluo As Double
Dim VComisiones As Double
Dim VTotal As Double
Dim VFestivo As String
Dim VFechaVencimiento As Date
Dim VDiasCambio As Integer
Private Sub Aceptar_Click()
    '----- Valido Abono a Capital en Cero
    If Val(Campo(0).Text) = 0 Then
       MensajeError "El Valor del Abono a Capital NO puede ser CERO"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(0).Text) = "SI" Then
       MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Abono a Capital mayor que Préstamo
    If Val(Campo(0).Text) > PrestamoGLOBAL Then
       MensajeError "El Valor del Abono a Capital NO puede ser MAYOR que el Valor del Préstamo"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Acepto el Abono a Capital
    SwESCAPE = True
    AbonoGLOBAL = Val(Campo(0).Text)
    PrestamoGLOBAL = Val(StripString(LPrestamo.Caption))
    ComisionGLOBAL = Val(Comision.Caption)
    VencimientoGLOBAL = Val(Left(Vencimiento(0).Text, 2))
    ValorComercialGLOBAL = Val(StripString(ValorComercial.Caption))
    ComisionesGLOBAL = Val(StripString(Comisiones.Caption))
    FVencimientoGLOBAL = TFechaVencimiento.Caption
    DiasCambioGLOBAL = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
    Unload Me
End Sub
Private Sub Campo_Change(Index As Integer)
    If Index = 0 Then
       LPrestamo.Caption = Format(PrestamoGLOBAL - Val(Campo(0).Text), "$###,###,##0.00")
       CalculaPagos
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
Private Sub Comision_DblClick()
    '----- Pido Autorización del Cambio de Comisiones
    SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(11)"
    SWAutorizado = False
    NoUsuarioAutorizoGLOBAL = 0
    MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio"
    MBCapturaUsuario.Show 1
    DoEvents
    If SWAutorizado = False Then
       Mensaje "Usted NO tiene permiso para cambiar la Comisión de la Nueva Boleta"
       Exit Sub
    End If
    '----- Capturo Nuevo Interes
    CantidadPASO = VComision
    MotivoPASO = "*"
    MotivoInteresPASO = "*"
    DoEvents
    MBCapturaInteres.Show 1
    DoEvents
    If CantidadPASO <> 0 Then
       VComision = CantidadPASO
       MotivoInteresPASO = MotivoPASO
       Comision.Caption = Format(VComision, "##0.00")
       CalculaPagos
    End If
    Aceptar.SetFocus
End Sub
Private Sub Form_Load()
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Cargo Días de Vencimiento del Préstamo Tradicional
    Vencimiento(0).AddItem "30 DIAS"
    Vencimiento(0).AddItem "15 DIAS"
    Vencimiento(0).AddItem "07 DIAS"
    Vencimiento(0).ListIndex = 0
    '----- Cargo Valores del Préstamo Original
    LPrestamo.Caption = Format(PrestamoGLOBAL, "$###,###,##0.00")
    Vencimiento(0).Text = Format(VencimientoGLOBAL, "00") + " DIAS"
    Campo(0).Text = "0.00"
    VComision = ComisionGLOBAL
    Vencimiento_Click 0
    '----- Calculo Pagos
    Call CalculaPagos
End Sub
Private Sub Vencimiento_Click(Index As Integer)
    If Index = 0 Then
       '----- Calculo Próximo Vencimiento
       VFechaVencimiento = DameFechaVencimientoTradicional(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), Val(Left(Vencimiento(0).Text, 2)), VFestivo)
       TFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
       '----- Obtengo Días Reales de Vencimiento
       VDiasCambio = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
       '----- Calculo Días Reales
       VDias.Caption = VDiasCambio & " Días"
       '----- Despliego Comisión
       Comision.Caption = Format(VComision, "##0.00")
       '----- Determina Comisión
       DeterminaComision
       '----- Calculo Total a Pagar
       CalculaPagos
       DoEvents
    End If
End Sub
Private Sub Vencimiento_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Vencimiento_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CalculaPagos()
    '----- Determino Valor Comercial
    ValorComercial.Caption = Format(Val(StripString(LPrestamo.Caption)) * (1 + (VAvaluo / 100)), "$###,###,##0.00")
    '----- Determino Comisión para Cálculo
    Comision.Caption = Format(VComision, "##0.00")
    '----- Calculo Total a Pagar
    VTotal = Val(StripString(LPrestamo.Caption)) * (1 + (VComision / 100))
    Total.Caption = Format(VTotal, "$###,###,##0.00")
    '----- Calculo solo valor de Comisiones
    VComisiones = Val(StripString(LPrestamo.Caption)) * (VComision / 100)
    Comisiones.Caption = Format(VComisiones, "$###,###,##0.00")
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VComisionOriginal = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAvaluo = IIf(IsNull(D0!Avaluo), 0, D0!Avaluo)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "N0", Trim(D0!TomarFestivos))
    Else
       VAvaluo = 0: VFestivo = "NO": VComisionOriginal = 0
    End If
End Sub
Private Sub DeterminaComision()

    Exit Sub

    '----- Cambio Interes para Autos
    If CategoriaGLOBAL = 4 Then
       '----- Defino Comisión según Días de Vencimiento
       Select Case Val(Left(Vencimiento(0).Text, 2))
              Case Is = 30
                   VComision = 10
              Case Is = 15
                   VComision = 6
              Case Is = 7
                   VComision = 5
       End Select
    Else
       '----- Defino Comisión según Días de Vencimiento
       Select Case Val(Left(Vencimiento(0).Text, 2))
              Case Is = 30
                   VComision = VComisionOriginal
              Case Is = 15
                   VComision = Val(Format(VComisionOriginal / 2, "0000.00"))
              Case Is = 7
                   VComision = Val(Format(VComisionOriginal / 4, "0000.00"))
       End Select
    End If
End Sub

