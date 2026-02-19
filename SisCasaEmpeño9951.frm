VERSION 5.00
Begin VB.Form MBCapturaCambiatePagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Cambio a Pagos"
   ClientHeight    =   5955
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7050
   Icon            =   "SisCasaEmpeño9951.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5955
   ScaleWidth      =   7050
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   5955
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   7035
      Begin VB.ComboBox Promocion 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   1680
         Width           =   5295
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H000080FF&
         Height          =   315
         Index           =   0
         Left            =   1680
         TabIndex        =   3
         Top             =   2400
         Width           =   1755
      End
      Begin VB.CommandButton CalculoVencimientos 
         Caption         =   "Cálculo de &Vencimientos de Pagos"
         Height          =   495
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         ToolTipText     =   "Cálculo de Vencimientos de Pagos"
         Top             =   4740
         Width           =   3315
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   180
         TabIndex        =   4
         Top             =   5280
         Width           =   1635
      End
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1860
         TabIndex        =   5
         Top             =   5280
         Width           =   1635
      End
      Begin VB.ComboBox Plazos 
         Height          =   315
         Index           =   1
         Left            =   1680
         TabIndex        =   1
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox Plazos 
         Height          =   315
         Index           =   0
         Left            =   1680
         TabIndex        =   0
         Top             =   960
         Width           =   2295
      End
      Begin VB.Image Image1 
         Height          =   705
         Left            =   2220
         Picture         =   "SisCasaEmpeño9951.frx":030A
         Top             =   180
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Promoción:"
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   27
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Diferencia 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   5160
         TabIndex        =   26
         Top             =   2760
         Width           =   1755
      End
      Begin VB.Label PrestamoOriginal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   5160
         TabIndex        =   22
         Top             =   2400
         Width           =   1755
      End
      Begin VB.Label Total 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   15
         Top             =   4200
         Width           =   1755
      End
      Begin VB.Label Interes 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   14
         Top             =   3120
         Width           =   1755
      End
      Begin VB.Label ValorComercial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   13
         Top             =   2760
         Width           =   1755
      End
      Begin VB.Label PagoPlazo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   12
         Top             =   3480
         Width           =   1755
      End
      Begin VB.Label UltimoPago 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   11
         Top             =   3840
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   10
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   9
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Pagos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1680
         TabIndex        =   7
         Top             =   2040
         Width           =   615
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   8
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   2820
         Width           =   1875
      End
      Begin VB.Label Label20 
         Caption         =   "% de Comisión:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   3180
         Width           =   1815
      End
      Begin VB.Label Label22 
         Caption         =   "Pago:"
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   3540
         Width           =   1815
      End
      Begin VB.Label Label21 
         Caption         =   "Ultimo Pago:"
         Height          =   195
         Left            =   180
         TabIndex        =   21
         Top             =   3900
         Width           =   2175
      End
      Begin VB.Label Label10 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   4260
         Width           =   1755
      End
      Begin VB.Label Label1 
         Caption         =   "Valor Original:"
         Height          =   195
         Left            =   3540
         TabIndex        =   24
         Top             =   2460
         Width           =   1995
      End
      Begin VB.Label Label2 
         Caption         =   "Diferencia a Entregar:"
         Height          =   195
         Left            =   3540
         TabIndex        =   25
         Top             =   2820
         Width           =   1935
      End
      Begin VB.Label Label18 
         Caption         =   "Valor del Préstamo:"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   2460
         Width           =   2475
      End
   End
End
Attribute VB_Name = "MBCapturaCambiatePagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaCambiatePagos
'   ARCHIVO     : SisCasaEmpeño9951.frm
'   FUNCION     : OPCIONES: BOLETAS: CAMBIATE A PAGOS
'   FECHA INICIO: 10-FEB-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VPeriodo As Integer
Dim VPeriodos As Integer
Dim VInteres As Double
Dim VRInteres As Double
Dim VIntereses As Double
Dim VAvaluo As Double
Dim VIva As Double
Dim VFestivo As String
Dim VPrestamo As Double
Dim VMeses As Integer
Dim VInteresTotal As Double
Dim VTotal As Double
Dim VPagos As Double
Dim VPagosNatural As Integer
Dim VUltimoPago As Double
Dim VOro(15, 4) As Double
Dim IOro As Integer
Dim VDatos(15) As Double
Dim VTipoCotizacion As Integer
Dim VNumeroPeriodo As Integer
Dim VNumeroPagos As Integer
Dim VRate As Double
Dim VVencimientos As String
Private Sub Aceptar_Click()
    '----- Valido Préstamo
    If Val(StripString(Campo(0).Text)) < Val(StripString(PrestamoOriginal.Caption)) Then
       MensajeError "Valor de Préstamo INVALIDO"
       Campo(0).SetFocus
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Exit Sub
    End If
    '----- Pido Autorización de Promoción
    If Trim(Promocion.Text) <> "SIN PROMOCION" Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Promociones"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para dar una Promoción"
          Promocion.Text = "SIN PROMOCION"
          Promocion.SetFocus
          Exit Sub
       End If
       NoUsuarioPromocionesGLOBAL = NoUsuarioAutorizoGLOBAL
    End If
    '----- Aceptar
    SwESCAPE = True
    PrestamoGLOBAL = Val(StripString(Campo(0).Text))
    ValorComercialGLOBAL = Val(StripString(ValorComercial.Caption))
    ComisionGLOBAL = Val(Interes.Caption)
    MesesGLOBAL = Val(Left(Plazos(0).Text, 2))
    TipoPagoGLOBAL = Val(Left(Plazos(1).Text, 1))
    PagosGLOBAL = Val(Pagos.Caption)
    PagoFijoGLOBAL = Val(StripString(PagoPlazo.Caption))
    UltimoPagoFijoGLOBAL = Val(StripString(UltimoPago.Caption))
    NumeroPromocionPASO = DameNumeroPromocion(Trim(Promocion.Text))
    DiferenciaGLOBAL = Val(StripString(Diferencia.Caption))
    Unload Me
End Sub
Private Sub CalculoVencimientos_Click()
    '----- Cálculo de Vencimientos
    FechaPASO = Format(FechaSISTEMA, "dd/mm/yyyy")
    PagosPASO = Val(Pagos.Caption)
    Select Case Val(Left(Plazos(1).Text, 1))
           Case Is = 1
                PeriodoPASO = 7
                VNumeroPagos = 4
           Case Is = 2
                PeriodoPASO = 15
                VNumeroPagos = 2
           Case Is = 3
                PeriodoPASO = 30
                VNumeroPagos = 1
    End Select
    '----- Simulacion de Pagos
    VRate = (VInteres / 100) / VNumeroPagos
    VPagos = Round(Pmt(VRate, PagosPASO, VPrestamo * -1), 0)
    VUltimoPago = DameUltimoPagosFijo(VPrestamo, VRate, VPagos, PagosPASO)
    VVencimientos = GeneraTablaAmortizacion(PagosPASO, FechaPASO, PromocionPASO, PeriodoPASO, VFestivo, IvaGLOBAL, 0, 0, VPagos, VUltimoPago, VPrestamo, VRate, "S", 0, 0, 0, 0, 0)
    MBDespliegaVencimientos.Campo.Text = " Días de Regalo : " & Format(PromocionPASO, "##0") + Salto + _
                                         " Plazo de Pago  : " & Plazos(0).Text + Salto + _
                                         " Período de Pago: " & Trim(Mid(Plazos(1).Text, 3, 15)) + Salto + _
                                         " Préstamo       : " & Format(VPrestamo, "$###,##0.00") + Salto & Salto + VVencimientos
    MBDespliegaVencimientos.Show 1
End Sub
Private Sub Campo_Change(Index As Integer)
    Diferencia.Caption = Format(Val(StripString(Campo(0).Text)) - Val(StripString(PrestamoOriginal.Caption)), "$###,###,##0.00")
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(0).Text = Format(Campo(0).Text, "#######0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          If Val(StripString(Campo(0).Text)) < Val(StripString(PrestamoOriginal.Caption)) Then
             MensajeError "Valor de Préstamo INVALIDO"
             Campo(0).SetFocus
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(0).Text = Format(Campo(0).Text, "$##,###,##0.00")
    Campo(Index).BackColor = WHITE
    If Val(StripString(Campo(0).Text)) <> 0 Then
       CalculaPagos
    End If
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Cargo Períodos de Préstamo
    Plazos(1).AddItem "1 SEMANAL"
    Plazos(1).AddItem "2 QUINCENAL"
    Plazos(1).AddItem "3 MENSUAL"
    Plazos(1).ListIndex = 0
    '----- Cargo Meses de Préstamo
    Plazos(0).AddItem "01 MESES"
    Plazos(0).AddItem "02 MESES"
    Plazos(0).AddItem "03 MESES"
    Plazos(0).AddItem "04 MESES"
    Plazos(0).AddItem "05 MESES"
    Plazos(0).AddItem "06 MESES"
    Plazos(0).AddItem "07 MESES"
    Plazos(0).AddItem "08 MESES"
    Plazos(0).AddItem "09 MESES"
    Plazos(0).AddItem "10 MESES"
    Plazos(0).AddItem "11 MESES"
    Plazos(0).AddItem "12 MESES"
    Plazos(0).ListIndex = 0
    '----- Formato de Campos
    Campo(0).MaxLength = 12
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Cargo Promociones
    CargoPromociones
    '----- Cargo Cotizaciones de Oro
    CargoCotizaciones
    '----- Cargo Gramos de la Boleta
    CargoGramos FolioGLOBAL
    '----- Determino Préstamo
    PrestamoOriginal.Caption = Format(PrestamoGLOBAL, "$###,###,##0.00")
    Campo(0).Text = PrestamoOriginal.Caption
    Diferencia.Caption = Format(Val(StripString(Campo(0).Text)) - Val(StripString(PrestamoOriginal.Caption)), "$###,###,##0.00")
    '----- Verifica Interes
    VRInteres = VerificaInteres(NoSucursalGLOBAL, CategoriaGLOBAL, Val(StripString(Campo(0).Text)), Val(Left(Plazos(0).Text, 2)))
    If VRInteres <> 0 Then
       VInteres = IIf(InteresDescuentoPASO = 0, VRInteres, Round(VRInteres - (VRInteres * (InteresDescuentoPASO / 100)), 0))
       Interes.Caption = Format(VInteres, "##0.00")
    End If
    If Val(StripString(Campo(0).Text)) <> 0 Then
       CalculaPagos
    End If
End Sub
Private Sub Interes_DblClick()
    If Val(StripString(Campo(0).Text)) <> 0 Then
       '----- Pido Autorización para la Bonificación de Comisiones
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Bonificación Comisiones"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Cambiar las Comisiones de la Nueva Boleta"
          Exit Sub
       End If
       NoUsuarioComisionGLOBAL = NoUsuarioAutorizoGLOBAL
       '----- Determino Bonificación de Comisiones
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaComisiones.Show 1
       DoEvents
       '----- Sustituyo Nueva Comisión
       VInteres = CantidadPASO
       MotivoComisionGLOBAL = MotivoPASO
       If Val(StripString(Campo(0).Text)) <> 0 Then
          CalculaPagos
       End If
       Aceptar.SetFocus
    End If
End Sub
Private Sub Plazos_Click(Index As Integer)
    '----- Recalculo la Cantidad de Pagos
    Select Case Val(Left(Plazos(1).Text, 1))
           Case Is = 1
                '----- Semanal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 4
                VNumeroPeriodo = 4
           Case Is = 2
                '----- Quincenal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 2
                VNumeroPeriodo = 2
           Case Is = 3
                '----- Mensual
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 1
                VNumeroPeriodo = 1
    End Select
    '----- Obtengo Días de Regalo y Porcentaje de Descuento de Intereses de la Promoción
    PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
    InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
    '----- Verifica Interes
    VRInteres = VerificaInteres(NoSucursalGLOBAL, CategoriaGLOBAL, Val(StripString(Campo(0).Text)), Val(Left(Plazos(0).Text, 2)))
    If VRInteres <> 0 Then
       VInteres = IIf(InteresDescuentoPASO = 0, VRInteres, Round(VRInteres - (VRInteres * (InteresDescuentoPASO / 100)), 0))
       Interes.Caption = Format(VInteres, "##0.00")
    End If
    '----- Calculo Pagos
    If Val(StripString(Campo(0).Text)) <> 0 Then
       CalculaPagos
    End If
End Sub
Private Sub Plazos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Plazos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CalculaPagos()
    '----- Recalculo la Cantidad de Pagos
    Select Case Val(Left(Plazos(1).Text, 1))
           Case Is = 1
                '----- Semanal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 4
                VNumeroPeriodo = 4
           Case Is = 2
                '----- Quincenal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 2
                VNumeroPeriodo = 2
           Case Is = 3
                '----- Mensual
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 1
                VNumeroPeriodo = 1
    End Select
    '----- Determino Valor de Préstamo Nuevo
    PrestamoGLOBAL = Val(StripString(Campo(0).Text))
    '----- Determino Valor Comercial
    ValorComercial.Caption = Format(PrestamoGLOBAL * (1 + (VAvaluo / 100)), "$###,###,##0.00")
    '----- Determino Interes para Cálculo
    Interes.Caption = Format(VInteres, "##0.00")
    '----- Calculo Valores
    VPeriodos = Val(Pagos.Caption)
    VRate = (VInteres / 100) / VNumeroPeriodo
    VPagos = Round(Pmt(VRate, VPeriodos, PrestamoGLOBAL * -1), 0)
    VUltimoPago = DameUltimoPagosFijo(PrestamoGLOBAL, VRate, VPagos, VPeriodos)
    VTotal = (VPagos * (VPeriodos - 1)) + VUltimoPago
    VIntereses = VTotal - PrestamoGLOBAL
    '----- Obtengo Valores para Calculo
    VPrestamo = PrestamoGLOBAL
    VMeses = Val(Left(Plazos(0).Text, 2))
    '----- Despliego Total a Pagar
    Total.Caption = Format(VTotal, "$###,###,##0.00")
    '----- Despliego Pago REDONDEADO
    PagoPlazo.Caption = Format(VPagos, "$###,##0.00")
    '----- Despliego Ultimo Pago REDONDEADO
    UltimoPago.Caption = Format(VUltimoPago, "$###,##0.00")
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VInteres = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAvaluo = IIf(IsNull(D0!Avaluo), 0, D0!Avaluo)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "NO", Trim(D0!TomarFestivos))
    Else
       VInteres = 0: VAvaluo = 0: VFestivo = "NO"
    End If
End Sub
Private Sub CargoCotizaciones()
    '----- Cargo las Cotizaciones del Oro y las Monedas de Oro
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionOro WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VOro(2, 1) = IIf(IsNull(D1!CG8K1), 0, D1!CG8K1)
       VOro(2, 2) = IIf(IsNull(D1!CG8K2), 0, D1!CG8K2)
       VOro(2, 3) = IIf(IsNull(D1!CG8K3), 0, D1!CG8K3)
       VOro(2, 4) = IIf(IsNull(D1!CG8K4), 0, D1!CG8K4)
       VOro(3, 1) = IIf(IsNull(D1!CG10K1), 0, D1!CG10K1)
       VOro(3, 2) = IIf(IsNull(D1!CG10K2), 0, D1!CG10K2)
       VOro(3, 3) = IIf(IsNull(D1!CG10K3), 0, D1!CG10K3)
       VOro(3, 4) = IIf(IsNull(D1!CG10K4), 0, D1!CG10K4)
       VOro(4, 1) = IIf(IsNull(D1!CG14K1), 0, D1!CG14K1)
       VOro(4, 2) = IIf(IsNull(D1!CG14K2), 0, D1!CG14K2)
       VOro(4, 3) = IIf(IsNull(D1!CG14K3), 0, D1!CG14K3)
       VOro(4, 4) = IIf(IsNull(D1!CG14K4), 0, D1!CG14K4)
       VOro(5, 1) = IIf(IsNull(D1!CG18K1), 0, D1!CG18K1)
       VOro(5, 2) = IIf(IsNull(D1!CG18K2), 0, D1!CG18K2)
       VOro(5, 3) = IIf(IsNull(D1!CG18K3), 0, D1!CG18K3)
       VOro(5, 4) = IIf(IsNull(D1!CG18K4), 0, D1!CG18K4)
       VOro(6, 1) = IIf(IsNull(D1!CG21K1), 0, D1!CG21K1)
       VOro(6, 2) = IIf(IsNull(D1!CG21K2), 0, D1!CG21K2)
       VOro(6, 3) = IIf(IsNull(D1!CG21K3), 0, D1!CG21K3)
       VOro(6, 4) = IIf(IsNull(D1!CG21K4), 0, D1!CG21K4)
       VOro(7, 1) = IIf(IsNull(D1!CGOroFino1), 0, D1!CGOroFino1)
       VOro(7, 2) = IIf(IsNull(D1!CGOroFino2), 0, D1!CGOroFino2)
       VOro(7, 3) = IIf(IsNull(D1!CGOroFino3), 0, D1!CGOroFino3)
       VOro(7, 4) = IIf(IsNull(D1!CGOroFino4), 0, D1!CGOroFino4)
       VOro(8, 1) = IIf(IsNull(D1!CGMedalla1), 0, D1!CGMedalla1)
       VOro(8, 2) = IIf(IsNull(D1!CGMedalla2), 0, D1!CGMedalla2)
       VOro(8, 3) = IIf(IsNull(D1!CGMedalla3), 0, D1!CGMedalla3)
       VOro(8, 4) = IIf(IsNull(D1!CGMedalla4), 0, D1!CGMedalla4)
       VOro(9, 1) = IIf(IsNull(D1!CM21), 0, D1!CM21)
       VOro(9, 2) = IIf(IsNull(D1!CM22), 0, D1!CM22)
       VOro(9, 3) = IIf(IsNull(D1!CM23), 0, D1!CM23)
       VOro(9, 4) = IIf(IsNull(D1!CM24), 0, D1!CM24)
       VOro(10, 1) = IIf(IsNull(D1!CM251), 0, D1!CM251)
       VOro(10, 2) = IIf(IsNull(D1!CM252), 0, D1!CM252)
       VOro(10, 3) = IIf(IsNull(D1!CM253), 0, D1!CM253)
       VOro(10, 4) = IIf(IsNull(D1!CM254), 0, D1!CM254)
       VOro(11, 1) = IIf(IsNull(D1!CM51), 0, D1!CM51)
       VOro(11, 2) = IIf(IsNull(D1!CM52), 0, D1!CM52)
       VOro(11, 3) = IIf(IsNull(D1!CM53), 0, D1!CM53)
       VOro(11, 4) = IIf(IsNull(D1!CM54), 0, D1!CM54)
       VOro(12, 1) = IIf(IsNull(D1!CM101), 0, D1!CM101)
       VOro(12, 2) = IIf(IsNull(D1!CM102), 0, D1!CM102)
       VOro(12, 3) = IIf(IsNull(D1!CM103), 0, D1!CM103)
       VOro(12, 4) = IIf(IsNull(D1!CM104), 0, D1!CM104)
       VOro(13, 1) = IIf(IsNull(D1!CM201), 0, D1!CM201)
       VOro(13, 2) = IIf(IsNull(D1!CM202), 0, D1!CM202)
       VOro(13, 3) = IIf(IsNull(D1!CM203), 0, D1!CM203)
       VOro(13, 4) = IIf(IsNull(D1!CM204), 0, D1!CM204)
       VOro(14, 1) = IIf(IsNull(D1!CM501), 0, D1!CM501)
       VOro(14, 2) = IIf(IsNull(D1!CM502), 0, D1!CM502)
       VOro(14, 3) = IIf(IsNull(D1!CM503), 0, D1!CM503)
       VOro(14, 4) = IIf(IsNull(D1!CM504), 0, D1!CM504)
    Else
       For I = 2 To 14
           VOro(I, 1) = 0
           VOro(I, 2) = 0
           VOro(I, 3) = 0
           VOro(I, 4) = 0
       Next I
    End If
End Sub
Function CotizaORO() As Double
    '----- Cotizo solamente categoría de ORO
    CotizaORO = 0
    If CategoriaGLOBAL = 1 Then
       '----- Obtengo la Cotización del Oro y las Monedas
       For IOro = 2 To 14
           CotizaORO = CotizaORO + (VDatos(IOro) * VOro(IOro, VTipoCotizacion))
       Next IOro
       CotizaORO = Val(Format(CotizaORO, "00000000000000"))
    End If
    If CotizaORO = 0 Then
       CotizaORO = Val(StripString(PrestamoOriginal.Caption))
    End If
End Function
Private Sub CargoGramos(F As Long)
    '----- Cargo Gramos de la Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & F
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VDatos(2) = IIf(IsNull(D0!Valor01), 0, D0!Valor01)
       VDatos(3) = IIf(IsNull(D0!Valor02), 0, D0!Valor02)
       VDatos(4) = IIf(IsNull(D0!Valor03), 0, D0!Valor03)
       VDatos(5) = IIf(IsNull(D0!Valor04), 0, D0!Valor04)
       VDatos(6) = IIf(IsNull(D0!Valor05), 0, D0!Valor05)
       VDatos(7) = IIf(IsNull(D0!Valor06), 0, D0!Valor06)
       VDatos(8) = IIf(IsNull(D0!Valor07), 0, D0!Valor07)
       VDatos(9) = IIf(IsNull(D0!Valor08), 0, D0!Valor08)
       VDatos(10) = IIf(IsNull(D0!Valor09), 0, D0!Valor09)
       VDatos(11) = IIf(IsNull(D0!Valor10), 0, D0!Valor10)
       VDatos(12) = IIf(IsNull(D0!Valor11), 0, D0!Valor11)
       VDatos(13) = IIf(IsNull(D0!Valor12), 0, D0!Valor12)
       VDatos(14) = IIf(IsNull(D0!Valor13), 0, D0!Valor13)
       VTipoCotizacion = IIf(IsNull(D0!TipoCotizacion), 0, D0!TipoCotizacion)
    Else
       For I = 0 To 15
           VDatos(I) = 0
       Next I
    End If
End Sub
Private Sub CargoPromociones()
    '----- Cargo Promociones
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE Actividad = 1 ORDER BY NoPromocion"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Agrego Promoción
             Promocion.AddItem Trim(D0!NombrePromocion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Promocion.ListIndex = 0
    End If
End Sub
Private Sub Promocion_Click()
    '----- Obtengo Días de Regalo y Porcentaje de Descuento de Intereses de la Promoción
    PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
    InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
    '----- Recalculo Pago
    If Val(StripString(Campo(0).Text)) <> 0 Then
       '----- Verifica Interes
       VRInteres = VerificaInteres(NoSucursalGLOBAL, CategoriaGLOBAL, Val(StripString(Campo(0).Text)), Val(Left(Plazos(0).Text, 2)))
       If VRInteres <> 0 Then
          VInteres = IIf(InteresDescuentoPASO = 0, VRInteres, Round(VRInteres - (VRInteres * (InteresDescuentoPASO / 100)), 0))
          Interes.Caption = Format(VInteres, "##0.00")
       End If
       '----- Calculo Pagos
       If Val(StripString(Campo(0).Text)) <> 0 Then
          CalculaPagos
       End If
    End If
End Sub
Private Sub Promocion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Promocion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub

