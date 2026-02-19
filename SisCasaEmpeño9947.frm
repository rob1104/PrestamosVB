VERSION 5.00
Begin VB.Form MBCapturaCambiateTradicional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Cambiate a Tradicional"
   ClientHeight    =   4485
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7230
   Icon            =   "SisCasaEmpeño9947.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4485
   ScaleWidth      =   7230
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   4455
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7215
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   2
         Top             =   1860
         Width           =   1875
      End
      Begin VB.ComboBox Promocion 
         Height          =   315
         Left            =   1620
         TabIndex        =   1
         Top             =   1500
         Width           =   5475
      End
      Begin VB.ComboBox Vencimiento 
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   0
         Top             =   1140
         Width           =   1215
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   3780
         Width           =   1695
      End
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1860
         TabIndex        =   4
         Top             =   3780
         Width           =   1755
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   1800
         Picture         =   "SisCasaEmpeño9947.frx":030A
         Top             =   240
         Width           =   3390
      End
      Begin VB.Label Label18 
         Caption         =   "Valor del Préstamo:"
         Height          =   195
         Left            =   180
         TabIndex        =   23
         Top             =   1920
         Width           =   2475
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
         Left            =   5340
         TabIndex        =   20
         Top             =   1860
         Width           =   1755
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
         Left            =   5340
         TabIndex        =   19
         Top             =   2220
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Promoción:"
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   18
         Top             =   1560
         Width           =   1875
      End
      Begin VB.Label ValorComision 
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
         Left            =   1620
         TabIndex        =   16
         Top             =   2940
         Width           =   1875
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
         Left            =   2940
         TabIndex        =   15
         Top             =   1200
         Width           =   855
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
         Left            =   1620
         TabIndex        =   11
         Top             =   2220
         Width           =   1875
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
         Left            =   1620
         TabIndex        =   10
         Top             =   2580
         Width           =   1875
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
         Left            =   1620
         TabIndex        =   9
         Top             =   3300
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Vencimiento a:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   8
         Top             =   1200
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
         Left            =   4920
         TabIndex        =   6
         Top             =   1020
         Width           =   2175
      End
      Begin VB.Label Label9 
         Caption         =   "Vencimiento:"
         Height          =   195
         Index           =   2
         Left            =   3900
         TabIndex        =   7
         Top             =   1200
         Width           =   2475
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   2280
         Width           =   1875
      End
      Begin VB.Label Label20 
         Caption         =   "% de Comisión:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   2640
         Width           =   1815
      End
      Begin VB.Label Label10 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   3360
         Width           =   2355
      End
      Begin VB.Label Label2 
         Caption         =   "Comisión:"
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   3000
         Width           =   2355
      End
      Begin VB.Label Label1 
         Caption         =   "Valor Original:"
         Height          =   195
         Left            =   3720
         TabIndex        =   21
         Top             =   1920
         Width           =   1995
      End
      Begin VB.Label Label4 
         Caption         =   "Diferencia a Entregar:"
         Height          =   195
         Left            =   3720
         TabIndex        =   22
         Top             =   2280
         Width           =   1935
      End
   End
End
Attribute VB_Name = "MBCapturaCambiateTradicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaCambiateTradicional
'   ARCHIVO     : SisCasaEmpeño9947.frm
'   FUNCION     : OPCIONES: BOLETAS: CAMBIATE A TRADICIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VComision As Double
Dim VComisionOriginal As Double
Dim VAvaluo As Double
Dim VIva As Double
Dim VFestivo As String
Dim VPrestamo As Double
Dim VTotal As Double
Dim VDiasCambio As Integer
Dim VFechaVencimiento As String
Dim VOro(15, 4) As Double
Dim IOro As Integer
Dim VDatos(15) As Double
Dim VTipoCotizacion As Integer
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
    ValorComisionGLOBAL = Val(StripString(ValorComision.Caption))
    DiasVencimientoGLOBAL = Val(Left(Vencimiento(0).Text, 2))
    FechaVencimientoGLOBAL = TFechaVencimiento.Caption
    NumeroPromocionPASO = DameNumeroPromocion(Trim(Promocion.Text))
    DiferenciaGLOBAL = Val(StripString(Diferencia.Caption))
    Unload Me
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
    CalculaPagos
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
Private Sub Form_Load()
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
    '----- Cargo Días de Vencimiento del Préstamo Tradicional
    Vencimiento(0).AddItem "30 DIAS"
    Vencimiento(0).AddItem "15 DIAS"
    Vencimiento(0).AddItem "07 DIAS"
    Vencimiento(0).ListIndex = 0
End Sub
Private Sub Interes_Click()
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
       NoUsuarioVencimientoGLOBAL = NoUsuarioAutorizoGLOBAL
       '----- Determino Bonificación de Comisiones
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaComisiones.Show 1
       DoEvents
       '----- Sustituyo Nueva Comisión
       VComision = CantidadPASO
       MotivoVencimientoGLOBAL = MotivoPASO
       CalculaPagos
       Aceptar.SetFocus
    End If
End Sub
Private Sub Promocion_Click()
    '----- Obtengo Días de Regalo y Porcentaje de Descuento de Intereses de la Promoción
    PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
    InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
    CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
    '----- Defino Comisión según Días de Vencimiento
    DeterminaComision
    '----- Despliego Comisión
    Interes.Caption = Format(VComision, "##0.00")
    '----- Calculo Pagos
    CalculaPagos
    '----- Calculo Próximo Vencimiento
    VFechaVencimiento = DameFechaVencimientoTradicional(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) + PromocionPASO, Val(Left(Vencimiento(0).Text, 2)), VFestivo)
    TFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
    '----- Obtengo Días Reales de Vencimiento
    VDiasCambio = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
    '----- Calculo Días Reales
    VDias.Caption = VDiasCambio & " Días"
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
Private Sub Vencimiento_Click(Index As Integer)
    If Index = 0 Then
       '----- Obtengo Días de Regalo y Porcentaje de Descuento de Intereses de la Promoción
       PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
       InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
       CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
       '----- Calculo Próximo Vencimiento
       VFechaVencimiento = DameFechaVencimientoTradicional(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) + PromocionPASO, Val(Left(Vencimiento(0).Text, 2)), VFestivo)
       TFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
       '----- Obtengo Días Reales de Vencimiento
       VDiasCambio = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
       '----- Calculo Días Reales
       VDias.Caption = VDiasCambio & " Días"
       '----- Defino Comisión según Días de Vencimiento
       DeterminaComision
       '----- Despliego Comisión
       Interes.Caption = Format(VComision, "##0.00")
       '----- Calculo Pagos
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
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VComision = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VComisionOriginal = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAvaluo = IIf(IsNull(D0!Avaluo), 0, D0!Avaluo)
       VIva = IIf(IsNull(D0!Iva), 0, D0!Iva)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "NO", Trim(D0!TomarFestivos))
    Else
       VComision = 0: VComisionOriginal = 0: VAvaluo = 0: VIva = 0: VFestivo = "NO"
    End If
End Sub
Private Sub CalculaPagos()
    '----- Determino Valor Comercial
    ValorComercial.Caption = Format(Val(StripString(Campo(0).Text)) * (1 + (VAvaluo / 100)), "$###,###,##0.00")
    '----- Determino Interes para Cálculo
    Interes.Caption = Format(VComision, "##0.00")
    '----- Obtengo Valores para Calculo
    VPrestamo = Val(StripString(Campo(0).Text))
    '----- Calculo Valor Comision
    ValorComision.Caption = Format(VPrestamo * (VComision / 100), "$###,###,##0.00")
    '----- Calculo Total a Pagar
    VTotal = VPrestamo * (1 + (VComision / 100))
    Total.Caption = Format(VTotal, "$###,###,##0.00")
End Sub
Private Sub DeterminaComision()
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
                   VComision = IIf(InteresDescuentoPASO = 0, VComisionOriginal, Round(VComisionOriginal - (VComisionOriginal * (InteresDescuentoPASO / 100)), 0))
              Case Is = 15
                   VComision = Val(Format(VComisionOriginal / 2, "0000.00"))
              Case Is = 7
                   VComision = Val(Format(VComisionOriginal / 4, "0000.00"))
       End Select
    End If
    '----- Verifico Cambio de Comisión por Promoción
    If CambioComisionPASO <> 0 Then
       VComision = Format(CambioComisionPASO, "##0.00")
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

