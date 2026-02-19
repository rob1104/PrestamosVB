VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosCarteraAcumulada 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Cartera Acumulada"
   ClientHeight    =   2160
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7500
   Icon            =   "SisCasaEmpeño0208020106.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   7500
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   7395
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño0208020106.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño0208020106.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   1260
         TabIndex        =   0
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Index           =   1
         Left            =   4020
         TabIndex        =   2
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3060
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   7
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.PictureBox Avance 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   7335
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1740
      Width           =   7395
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   7500
      _ExtentX        =   13229
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   2400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020106.frx":34DA
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBReportesDiariosCarteraAcumulada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosCarteraAcumulada
'   ARCHIVO     : SisCasaEmpeño0208020106.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: CARTERA ACUMULADA
'   FECHA INICIO: 28-FEB-2011
'   FECHA U.MOD.: 04-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasEnajenar As Double
Dim VCantidades(90) As Double
Dim VCantidades2(90) As Double
Dim VFechaSaldoInicial As String
Dim VAjusteFinal As Double
Dim VAjusteFinalACUMULADO As Double
Dim VAjuste As Double
Dim VFechaInicial As String
Dim IDias As Integer
Dim VFechaBuscar As String
Dim VSaldoFinalCapital As Double
Dim VSaldoFinalInteres As Double
Dim VSaldoInicialCapital As Double
Dim VSaldoInicialInteres As Double
Dim VCapital As Double
Dim VInteres As Double
Dim VImporte As Double
Dim VComisionPP As Double
Dim VComisionAcumuladaPP As Double
Dim IFechaInicial As String
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
Dim VPrestamo As Double
Dim VFechaVencimiento As String
Dim VFechaPlazo As String
Dim VPlazo As String
Dim VDiasVencidos As Integer
Dim VBoletas As Integer
Dim FEnajena As String
Dim VPrestamoTradicional As Double
Dim VInteresTradicional As Double
Dim VBoletasTradicional As Integer
Dim VFechaCorte As String
Dim FolioSiguiente As Long
Dim VCapitalAdjudicacion01 As Double
Dim VInteresAdjudicacion01 As Double
Dim VCapitalAdjudicacion02 As Double
Dim VInteresAdjudicacion02 As Double
Private Sub CatFechas_Click(Index As Integer)
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha(Index).SetFocus
       Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Fecha(Index).SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Fecha_GotFocus(Index As Integer)
    Fecha(Index).BackColor = YELLOW
    Fecha(Index).SelStart = 0
    Fecha(Index).SelLength = Len(Fecha(Index).Text)
    ValorFirst = Fecha(Index).Text
End Sub
Private Sub Fecha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha(Index).Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click Index
    End If
End Sub
Private Sub Fecha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha(Index).Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha(Index).Text = ValorFirst
          Fecha(Index).SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus(Index As Integer)
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Pongo Default de Fechas
    Fecha(0).Text = "01/" + Format(FechaSISTEMA, "mm") + "/" + Format(FechaSISTEMA, "yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Obtengo Fecha Inicial de la Sucursal
    VFechaInicial = DameFechaInicialSucursalCartera(NoSucursalGLOBAL)
    If VFechaInicial = "N" Then
       Mensaje "NO hay Datos que Imprimir"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '***********************************************************************
    '*     CALCULO LOS SALDOS INICIALES DESDE EL INICIO DE LA SUCURSAL     *
    '***********************************************************************
    CalculaSaldos
    '----- Inicializo Cantidades
    For I = 1 To 90: VCantidades(I) = 0: Next I
    For I = 1 To 90: VCantidades2(I) = 0: Next I
    VAjusteFinal = 0: VAjusteFinalACUMULADO = 0: VComisionPP = 0: VComisionAcumuladaPP = 0
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteCarteraBUFFER")
    VCantidades(1) = VSaldoFinalCapital
    VCantidades(2) = VSaldoFinalInteres
    '*******************************************
    '*     P A G O S    A C U M U L A D O      *
    '*******************************************
    '----- Obtengo Préstamos Nuevos
    Registros = 21
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 1 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(3) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(4) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Pagos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 2 / Registros, True
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                If D1!EstatusPagoFijo = "PT" Then
                   VCantidades(5) = VCantidades(5) + Val(Format(D1!Capital, "000000000000.00"))
                   VCantidades(6) = VCantidades(6) + Val(Format(D1!InteresCapitalizado, "000000000000.00"))
                   VCantidades(33) = VCantidades(33) + D1!Importe
                   VCantidades(34) = VCantidades(34) + D1!Capital
                   VCantidades(35) = VCantidades(35) + D1!InteresCapitalizado
                Else
                   VCantidades(5) = VCantidades(5) + Val(Format(D1!Capital, "000000000000.00"))
                   VCantidades(33) = VCantidades(33) + D1!Importe
                   VCantidades(34) = VCantidades(34) + D1!Capital
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Comisión Proporcional por ReEstructura Préstamo
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 3 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 2 AND " & _
                "Estatus = 'A' AND " & _
                "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por ReEstructura Préstamo
       VCantidades(6) = VCantidades(6) + Val(Format(D1!SumaPago, "000000000000.00"))
       VComisionPP = Val(Format(D1!SumaPago, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 4 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SumaValorProporcional FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambio de Plan de Pago
       VCantidades(6) = VCantidades(6) + Val(Format(D1!SumaValorProporcional, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 5 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SumaComisionProporcional FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambiate a Tradicional
       VCantidades(6) = VCantidades(6) + Val(Format(D1!SumaComisionProporcional, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por Liquidación Total POR DIA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 6 / Registros, True
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEBoletas.Estatus = 'FA'"
    Else
       Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEBoletas.Estatus = 'FA'"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(29) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Almacenaje Cobrado en Liquidación Total como PENALIZACION
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 7 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 25 AND " & _
                "Estatus = 'A' AND " & _
              "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
               "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
       VCantidades(89) = IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
    End If
    '----- Obtengo Cancelación de Comisión por ReEstructura Préstamo POR DIA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 8 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
               "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'LV'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(31) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por Abono a Capital POR DIA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 10 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
               "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'AC'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(36) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 9 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(27) = Val(Format(D1!SumaPrestamo, "000000000000.00"))
       VCantidades(28) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 10 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalCancelar) AS SumaCapitalCancelar, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(38) = Val(Format(D1!SumaCapitalCancelar, "000000000000.00"))
       VCantidades(39) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Adjudicaciones Recuperadas
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 11 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe FROM SICAEBoletas " & _
          "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                             "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.Estatus = 'EN' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
               "(SICAEBoletas.FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEBoletas.FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Obtengo Capital, Interes e Importe del Pago
             VCapital = IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
             VInteres = IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
             VImporte = IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
             '----- Calculo Ajuste
             If VCapital <> 0 Or VInteres <> 0 Then
                VAjuste = VImporte - (VCapital + VInteres)
                VInteres = VInteres + VAjuste
             End If
             '----- Acumulo Valores
             VCantidades(7) = VCantidades(7) + VCapital
             VCantidades(8) = VCantidades(8) + VInteres
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Adjudicaciones por Cobrar
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 12 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus = 'EN' AND " & _
               "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(9) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(7)
       VCantidades(10) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(8)
    End If
    '******************************************************
    '*     T R A D I C I O N A L    A C U M U L A D O     *
    '******************************************************
    '----- Obtengo Préstamos Nuevos COMPRA DE ORO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 13 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "Periodo = 1 AND " & _
               "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(85) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(86) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Préstamos Nuevos TOTALES
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 14 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
               "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(56) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00"))) - VCantidades(85)
       VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(86)
    End If
    '----- Obtengo Liquidaciones Normales
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 15 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 4 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(59) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(60) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If
    '----- Obtengo Liquidaciones por Abono a Cuenta
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 16 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 5 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(67) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(68) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If
    '----- Obtengo Liquidaciones por Cambiate a Fijos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 17 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 6 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(69) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(70) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If
    '----- Obtengo Adjudicaciones COMPRA DE ORO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 18 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'EN' AND " & _
                "Periodo = 1 AND " & _
               "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(87) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
       VCantidades(88) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Adjudicaciones TOTALES
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 19 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'EN' AND " & _
               "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(61) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(87)
       VCantidades(62) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(88)
    End If
    '----- Obtengo Refrendos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 20 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 3 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(58) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
    End If
    '----- Notas de Crédito por Refrendos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 21 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SumaImporte FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR REFRENDO' AND " & _
                "Estatus = 'A' AND " & _
                "(FechaNota >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaNota <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(58) = VCantidades(58) - IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
    End If
    '***********************************************************
    '*     Calculo de Vigente y Vencido PAGOS     F I N A L    *
    '***********************************************************
    '----- Obtengo Universo de Pagos
    Registros = 10
    VAjusteFinalACUMULADO = 0: VComisionAcumuladaPP = 0
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 1 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Interes) AS SumaInteres, SUM(SICAEBoletas.Prestamo) AS SumaPrestamo " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus <> 'CA' AND " & _
                "SICAEBoletas.Estatus <> 'CN' AND " & _
                "SICAEBoletas.Estatus <> 'CI'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(80) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades2(81) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Vencido Total
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 2 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEPagosFijos.Interes) AS SumaInteres, SUM(SICAEPagosFijos.Capital) AS SumaCapital " & _
          "FROM SICAEPagosFijos " & _
          "WHERE SICAEPagosFijos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosFijos.FechaVencimiento < '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosFijos.Estatus = 'PE'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(13) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
       VCantidades2(14) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Comisión Proporcional por ReEstructura Préstamo ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 3 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 2 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por ReEstructura Préstamo
       VCantidades2(16) = VCantidades2(16) + Val(Format(D1!SumaPago, "000000000000.00"))
       VComisionAcumuladaPP = VComisionAcumuladaPP + Val(Format(D1!SumaPago, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 4 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SumaValorProporcional FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambio de Plan de Pago
       VCantidades2(16) = VCantidades2(16) + Val(Format(D1!SumaValorProporcional, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambiate a Tradicional ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 5 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SumaComisionProporcional FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambiate a Tradicional
       VCantidades2(16) = VCantidades2(16) + Val(Format(D1!SumaComisionProporcional, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por Liquidación Total ACUMULADA Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 6 / Registros, True
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEBoletas.Estatus = 'FA'"
    Else
       Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEBoletas.Estatus = 'FA'"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(30) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por ReEstructura Préstamo ACUMULADA Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 7 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'LV'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(74) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Determino Comisión de ReEstructura Préstamo sin Comisión
    VCantidades2(74) = VCantidades2(74) - VComisionAcumuladaPP
    '----- Obtengo Cancelación de Comisión por Abono a Capital ACUMULADA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 8 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'AC'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(37) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago ACUMULADO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 9 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(25) = Val(Format(D1!SumaPrestamo, "000000000000.00"))
       VCantidades2(26) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional ACUMULADO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 10 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalCancelar) AS SumaCapitalCancelar, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(40) = Val(Format(D1!SumaCapitalCancelar, "000000000000.00"))
       VCantidades2(41) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '************************************************************
    '*     Obtengo Pagos Totalizados y Acumulados     FINAL     *
    '************************************************************
    Set D1 = New ADODB.Recordset
    Avance.Cls
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
             "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, " & _
             "SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, " & _
             "SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
             "SICAEBoletas.Estatus AS EstatusBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
             "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, " & _
             "SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, " & _
             "SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
             "SICAEBoletas.Estatus AS EstatusBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CALCULO PAGOS FINAL  ", Avance, Contador / Registros, True
             '----- Valido Estatus de Boleta y de Pagos
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                If D1!EstatusPagoFijo = "PT" Then
                   VCantidades2(15) = VCantidades2(15) + Val(Format(D1!Capital, "000000000000.00"))
                   VCantidades2(16) = VCantidades2(16) + Val(Format(D1!InteresCapitalizado, "000000000000.00"))
                   VAjusteFinalACUMULADO = VAjusteFinalACUMULADO + (D1!Importe - (D1!Capital + D1!InteresCapitalizado))
                Else
                   VCantidades2(15) = VCantidades2(15) + Val(Format(D1!Capital, "000000000000.00"))
                   VAjusteFinalACUMULADO = VAjusteFinalACUMULADO + (D1!Importe - D1!Capital)
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************************************
    '*     Calculo de Adjudicaciones     FINAL     *
    '***********************************************
    VCapitalAdjudicacion02 = 0
    VInteresAdjudicacion02 = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT DISTINCT FechaEnajenacion FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "FechaEnajenacion <> ' ' AND " & _
                "FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' " & _
          "ORDER BY FechaEnajenacion"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CALCULO DE ADJUDICACIONES FINAL  ", Avance, Contador / Registros, True
             '----- Obtengo Adjudicaciones Recuperadas CATORCE
             VCapitalAdjudicacion01 = 0
             VInteresAdjudicacion01 = 0
             Set D2 = New ADODB.Recordset
             Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
                   "FROM SICAEBoletas " & _
                   "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                   "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                         "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                         "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                         "SICAEBoletas.Estatus = 'EN' AND " & _
                         "SICAEBoletas.FechaEnajenacion = '" & D1!FechaEnajenacion & "'"
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = False Then
                While Not D2.EOF
                      '----- Obtengo Capital, Interes e Importe del Pago
                      VCapital = IIf(IsNull(D2!Capital), 0, Val(Format(D2!Capital, "000000000000.00")))
                      VInteres = IIf(IsNull(D2!InteresCapitalizado), 0, Val(Format(D2!InteresCapitalizado, "000000000000.00")))
                      VImporte = IIf(IsNull(D2!Importe), 0, Val(Format(D2!Importe, "000000000000.00")))
                      '----- Calculo Ajuste
                      If VCapital <> 0 Or VInteres <> 0 Then
                         VAjuste = VImporte - (VCapital + VInteres)
                         VInteres = VInteres + VAjuste
                      End If
                      '----- Acumulo Valores
                      VCapitalAdjudicacion01 = VCapitalAdjudicacion01 + VCapital
                      VInteresAdjudicacion01 = VInteresAdjudicacion01 + VInteres
                      '----- Siguiente Registro
                      D2.MoveNext
                Wend
             End If
             '----- Obtengo Adjudicaciones por Cobrar
             Set D2 = New ADODB.Recordset
             Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                   "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                         "TipoPrestamo = 'PF' AND " & _
                         "Estatus = 'EN' AND " & _
                         "FechaEnajenacion = '" & D1!FechaEnajenacion & "'"
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = False Then
                VCapitalAdjudicacion02 = VCapitalAdjudicacion02 + (IIf(IsNull(D2!SumaCapital), 0, Val(Format(D2!SumaCapital, "000000000000.00"))) - VCapitalAdjudicacion01)
                VInteresAdjudicacion02 = VInteresAdjudicacion02 + (IIf(IsNull(D2!SumaInteres), 0, Val(Format(D2!SumaInteres, "000000000000.00"))) - VInteresAdjudicacion01)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Traspaso Adjudicaciones
    VCantidades2(23) = VCapitalAdjudicacion02
    VCantidades2(24) = VInteresAdjudicacion02
    '----- Calculo Cartera VIGENTE por Cobrar PAGOS
    VCantidades2(11) = VCantidades2(80) - VCantidades2(13) - VCantidades2(15) - VCantidades2(25) - VCantidades2(40) - VCantidades2(47) - VCantidades2(23)
    VCantidades2(12) = VCantidades2(81) - VCantidades2(14) - (VCantidades2(16) + VAjusteFinalACUMULADO) - VCantidades2(26) - VCantidades2(30) - VCantidades2(74) - VCantidades2(37) - VCantidades2(41) - VCantidades2(48) - VCantidades2(49) - VCantidades2(24)
    '*********************************************************************
    '*     Calculo de Vigente y Vencido TRADICIONAL     I N I C I A L    *
    '*********************************************************************
    Registros = 7
    '*************************
    '*     V E N C I D O     *
    '*************************
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 1 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Capital) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletasTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'PE' AND " & _
                "FechaVencimiento < '" & FEnajena & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(65) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(66) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '------ Recalculo Vigente
    VCantidades(63) = VCantidades(63) - VCantidades(65)
    VCantidades(64) = VCantidades(64) - VCantidades(66)
    '*****************************************************************
    '*     Calculo de Vigente y Vencido TRADICIONAL     F I N A L    *
    '*****************************************************************
    '*************************
    '*     V I G E N T E     *
    '*************************
    '------ Calculo Todas las Boletas Vigentes
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 2 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Prestamo) AS SumaPrestamo, SUM(SICAEBoletas.Interes) AS SumaInteres " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus NOT IN ('CA','CN','CI') AND " & _
                "SICAEBoletas.TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(63) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades2(64) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Sumo Enanejaciones y Liquidaciones por Adjudicación
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 3 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Prestamo) AS SumaPrestamo, SUM(SICAEBoletas.Interes) AS SumaInteres " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus IN ('EN','FE') AND " & _
                "SICAEBoletas.TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(63) = VCantidades2(63) - IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades2(64) = VCantidades2(64) - IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Sumo Liquidaciones, Abonos a Capital y Cambios a Pagos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 4 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteres " & _
          "FROM SICAEMovimientosCaja " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEMovimientosCaja.TipoPrestamo = 'TR' AND " & _
                "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6)"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(63) = VCantidades2(63) - IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades2(64) = VCantidades2(64) - IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '*************************
    '*     V E N C I D O     *
    '*************************
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 5 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Capital) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletasTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'PE' AND " & _
                "FechaVencimiento < '" & FEnajena & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(65) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades2(66) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '------ Recalculo Vigente
    VCantidades2(63) = VCantidades2(63) - VCantidades2(65)
    VCantidades2(64) = VCantidades2(64) - VCantidades2(66)
    '*******************************************************
    '*     I N V E N T A R I O    D E    B O L E T A S     *
    '*******************************************************
    '----- Calculo de Inventario de Boletas PAGOS
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 6 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Count(Folio) AS SumaBoletas FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus = 'PE'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(1) = IIf(IsNull(D1!SumaBoletas), 0, D1!SumaBoletas)
    End If
    '----- Calculo de Inventario de Boletas TRADICIONAL
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 7 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Count(Folio) AS SumaBoletas FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'PE'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades2(2) = IIf(IsNull(D1!SumaBoletas), 0, D1!SumaBoletas)
    End If
    '----- Calculo Ajuste Final
    VAjusteFinal = VCantidades(33) - (VCantidades(34) + VCantidades(35))
    '***************************************************
    '*     B U F F E R    D E    I M P R E S I O N     *
    '***************************************************
    '----- Inserto Resultados en el Buffer de Impresión
    Sql = "INSERT INTO ReporteCarteraBUFFER(SaldoInicialCapital, SaldoInicialInteres, PrestamosCapital, PrestamosInteres, PagosCapital, PagosInteres, EnajenacionCapitalRecuperado, EnajenacionInteresRecuperado, EnajenacionCapitalPorCobrar, EnajenacionInteresPorCobrar, VigenteCapital, VigenteInteres, VencidoCapital, VencidoInteres, Ajuste, CancelacionCapitalPlanPago, CancelacionComisionPlanPago, CancelacionComision, CancelacionPPExpress, CancelacionAbonoCapital, CancelacionCapitalCambiateTradicional, CancelacionComisionCambiateTradicional, PagosCapitalLiquidacionEnajenacion, PagosComisionLiquidacionEnajenacion, CancelacionComisionLiquidacionEnajenacion, ComisionPagada, PosibleCapitalEnajenar, PosibleComisionEnajenar, PosiblesBoletasEnajenar, " & _
          "PNCapitalTradicional, PNInteresTradicional, REInteresTradicional, LICapitalTradicional, LIInteresTradicional, ENCapitalTradicional, ENInteresTradicional, PCCapitalTradicional, PCInteresTradicional, VECapitalTradicional, VEInteresTradicional, ACCapitalTradicional, ACInteresTradicional, CFCapitalTradicional, CFInteresTradicional, PosibleEnajenacionCapitalTR, PosibleEnajenacionInteresTR, PosibleEnajenacionBoletasTR, IVA, LECapitalTradicional, LEComisionPropTradicional, LEComisionRestTradicional, Cero, ComisionPagadaTradicional, VigenteCapitalF, VigenteInteresF, VencidoCapitalF, VencidoInteresF, PCCapitalTradicionalF, PCInteresTradicionalF, VECapitalTradicionalF, VEInteresTradicionalF, BoletasPagoFacil, BoletasTradicional, " & _
          "CompraOroPNCapital, CompraOroPNComision, CompraOroENCapital, CompraOroENComision, PenalizacionLA) " & _
          "VALUES(" & VCantidades(1) & ", " & VCantidades(2) & ", " & VCantidades(3) & ", " & VCantidades(4) & ", " & VCantidades(5) & ", " & VCantidades(6) & ", " & VCantidades(7) & ", " & VCantidades(8) & ", " & VCantidades(9) & ", " & VCantidades(10) & ", " & VCantidades(11) & ", " & VCantidades(12) & ", " & VCantidades(13) & ", " & VCantidades(14) & ", " & VAjusteFinal & ", " & VCantidades(27) & ", " & VCantidades(28) & ", " & VCantidades(29) & ", " & VCantidades(31) - VComisionPP & ", " & VCantidades(36) & ", " & VCantidades(38) & ", " & VCantidades(39) & ", " & VCantidades(44) & ", " & VCantidades(45) & ", " & VCantidades(46) & ", " & VCantidades(55) & ", " & VPrestamo - VCapitalCobrado & ", " & VInteres - VInteresCobrado & ", " & VBoletas & ", " & _
          VCantidades(56) & ", " & VCantidades(57) & ", " & VCantidades(58) & ", " & VCantidades(59) & ", " & VCantidades(60) & ", " & VCantidades(61) & ", " & VCantidades(62) & ", " & VCantidades(63) & ", " & VCantidades(64) & ", " & VCantidades(65) & ", " & VCantidades(66) & ", " & VCantidades(67) & ", " & VCantidades(68) & ", " & VCantidades(69) & ", " & VCantidades(70) & ", " & VPrestamoTradicional & ", " & VInteresTradicional & ", " & VBoletasTradicional & ", " & IvaGLOBAL & ", " & VCantidades(71) & ", " & VCantidades(72) & ", " & VCantidades(73) & ", 0, " & VCantidades(75) & ", " & VCantidades2(11) & ", " & VCantidades2(12) & ", " & VCantidades2(13) & ", " & VCantidades2(14) & ", " & VCantidades2(63) & ", " & VCantidades2(64) & ", " & VCantidades2(65) & ", " & VCantidades2(66) & ", " & _
          VCantidades2(1) & ", " & VCantidades2(2) & ", " & VCantidades(85) & ", " & VCantidades(86) & ", " & VCantidades(87) & ", " & VCantidades(88) & ", " & VCantidades(89) & ")"
    SBUFFER.Execute (Sql)
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCarteraBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       '----- Reporte de Cartera Acumulada
       SCRParametro = "": SCROrden = 0
       VCRParametros = 12
       VCRReporte = "Sicae0208020106.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "CARTERA ACUMULADA"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaCartera": CRParametros(8) = "RANGO DE FECHAS DE: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " A " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "FechaSaldo": CRParametros(9) = IIf(VFechaSaldoInicial = "N", " ", Format(Format(Mid(VFechaSaldoInicial, 7, 2) + "/" + Mid(VFechaSaldoInicial, 5, 2) + "/" + Mid(VFechaSaldoInicial, 1, 4), "dd-mmm-yyyy"), ">"))
       TCRParametros(10) = "FechaInventario": CRParametros(10) = "Fecha de Cáluclo de Inventario de Boletas: " + Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(11) = "FechaInicial": CRParametros(11) = "Fecha Inicial: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(12) = "FechaFinal": CRParametros(12) = "Fecha Final: " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: CARTERA ACUMULADA"
       MBReporteGeneral.Show 1
    End If
    D2.Close
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    CatFechas(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(1).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
    Exit Sub
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VDiasEnajenar = IIf(IsNull(D0!DiasEnajenar), 0, D0!DiasEnajenar)
    Else
       VDiasEnajenar = 0
    End If
End Sub
Private Sub CalculaSaldos()
    '----- Obtengo Fecha de Corte Actual
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VFechaCorte = IIf(IsNull(D1!FechaCorteCartera), "", Mid(D1!FechaCorteCartera, 7, 2) + "/" + Mid(D1!FechaCorteCartera, 5, 2) + "/" + Mid(D1!FechaCorteCartera, 1, 4))
    Else
       VFechaCorte = Format(VFechaInicial, "dd/mm/yyyy")
    End If
    '----- Obtengo Saldo Inicial de Capital según Registro
    VSaldoFinalCapital = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 0)
    VSaldoFinalInteres = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 0)
    '----- Calculo Días de Funcionamiento de la Sucursal
    Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
    VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "yyyymmdd")
    '----- Valido si la Fecha de la Cartera es MENOR a la Fecha de Corte de la Cartera
    If CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) <= CDate(VFechaCorte) Then
       '----- Determino Fecha de Saldo Inicial
       VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "yyyymmdd")
       '----- Obtengo Saldo Inicial de Capital según Registro
       VSaldoFinalCapital = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 0)
       VSaldoFinalInteres = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 0)
    Else
       '----- Recorro todos los Días necesarios
       For IDias = 1 To Registros
           '----- Barra de Avance
           If Registros <> 0 Then
              UpdateStatus NARANJA, "CALCULANDO SALDOS  ", Avance, IDias / Registros, True
           End If
           '----- Inicializo Cantidades
           For I = 1 To 90: VCantidades(I) = 0: Next I
           VComisionPP = 0
           '----- Determio Fecha
           VFechaBuscar = Format(CDate(VFechaCorte) + IDias, "yyyymmdd")
           VCantidades(1) = VSaldoFinalCapital
           VCantidades(2) = VSaldoFinalInteres
           '*********************
           '*     P A G O S     *
           '*********************
           '----- Obtengo Préstamos Nuevos
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' " & _
                       "AND Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(3) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
              VCantidades(4) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '----- Obtengo Pagos
           Set D1 = New ADODB.Recordset
           If PlataformaDATOS = "ACCESS" Then
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
                    "FROM (SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
           Else
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
                    "FROM SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
           End If
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Recorro todos los registros seleccionados
              While Not D1.EOF
                    If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
                    Else
                       '----- Obtengo Capital e Interes Recuperado
                       If D1!EstatusPagoFijo = "PT" Then
                          VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
                          VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                          VCantidades(32) = VCantidades(32) + D1!Importe
                          VCantidades(33) = VCantidades(33) + D1!Capital
                          VCantidades(34) = VCantidades(34) + D1!InteresCapitalizado
                       Else
                          VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
                          VCantidades(32) = VCantidades(32) + D1!Importe
                          VCantidades(33) = VCantidades(33) + D1!Capital
                       End If
                    End If
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '----- Obtengo Comisión Proporcional por ReEstructura Préstamo
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPago = 2 AND " & _
                       "Estatus = 'A' AND " & _
                       "FechaMovimiento = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Agrego Comisión por ReEstructura Préstamo
              VCantidades(6) = VCantidades(6) + Val(Format(D1!SumaPago, "000000000000.00"))
              VComisionPP = Val(Format(D1!SumaPago, "000000000000.00"))
           End If
           '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(ValorProporcional) AS SumaValorProporcional FROM SICAEBoletasCanceladasVirtual " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                       "Estatus = 'A'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Agrego Comisión por Cambio de Plan de Pago
              VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaValorProporcional), 0, Val(Format(D1!SumaValorProporcional, "000000000000.00")))
           End If
           '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(ComisionProporcional) AS SumaComisionProporcional FROM SICAEBoletasCambiateTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaCambiate = '" & VFechaBuscar & "' AND " & _
                       "Estatus = 'A'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Agrego Comisión por Cambiate a Tradicional
              VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaComisionProporcional), 0, Val(Format(D1!SumaComisionProporcional, "000000000000.00")))
           End If
           '----- Obtengo Cancelación de Comisión por Liquidación Total
           Set D1 = New ADODB.Recordset
           If PlataformaDATOS = "ACCESS" Then
              Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
                    "FROM (SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus = 'PC' AND " & _
                          "SICAEBoletas.Estatus = 'FA'"
           Else
              Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
                    "FROM SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus = 'PC' AND " & _
                          "SICAEBoletas.Estatus = 'FA'"
           End If
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(29) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '----- Obtengo Almacenaje Cobrado en Liquidación Total como PENALIZACION
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPago = 25 AND " & _
                       "Estatus = 'A' AND " & _
                       "FechaMovimiento = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
              VCantidades(89) = IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
           End If
           '----- Obtengo Cancelación de Comisión por ReEstructura Préstamo
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                       "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'LV'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(31) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '----- Obtengo Cancelación de Comisión por Abono a Capital
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                       "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'AC'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(35) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCanceladasVirtual " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                       "Estatus = 'A'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(27) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
              VCantidades(28) = IIf(IsNull(D1!SumaComisionReal), 0, Val(Format(D1!SumaComisionReal, "000000000000.00")))
           End If
           '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(CapitalCancelar) AS SumaCapitalCancelar, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCambiateTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaCambiate = '" & VFechaBuscar & "' AND " & _
                       "Estatus = 'A'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(42) = IIf(IsNull(D1!SumaCapitalCancelar), 0, Val(Format(D1!SumaCapitalCancelar, "000000000000.00")))
              VCantidades(43) = IIf(IsNull(D1!SumaComisionReal), 0, Val(Format(D1!SumaComisionReal, "000000000000.00")))
           End If
           '----- Obtengo Adjudicaciones Recuperadas
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
                 "FROM SICAEBoletas " & _
                 "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                 "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEBoletas.Estatus = 'EN' AND " & _
                       "SICAEBoletas.FechaEnajenacion = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              While Not D1.EOF
                    '----- Obtengo Capital, Interes e Importe del Pago
                    VCapital = IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
                    VInteres = IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                    VImporte = IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
                    '----- Calculo Ajuste
                    If VCapital <> 0 Or VInteres <> 0 Then
                       VAjuste = VImporte - (VCapital + VInteres)
                       VInteres = VInteres + VAjuste
                    End If
                    '----- Acumulo Valores
                    VCantidades(7) = VCantidades(7) + VCapital
                    VCantidades(8) = VCantidades(8) + VInteres
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '----- Obtengo Adjudicaciones por Cobrar
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "Estatus = 'EN' AND " & _
                       "FechaEnajenacion = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(9) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(7)
              VCantidades(10) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(8)
           End If
           '*********************************
           '*     T R A D I C I O N A L     *
           '*********************************
           '----- Obtengo Préstamos Nuevos
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(56) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
              VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '----- Obtengo Liquidaciones NORMALES, por ABONO A CAPITAL y por CAMBIATE A PAGOS
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoMovimiento IN (4,5,6) AND " & _
                       "Estatus = 'A' AND " & _
                       "FechaMovimiento = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(59) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
              VCantidades(60) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
           End If
           '----- Obtengo Adjudicaciones
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "Estatus = 'EN' AND " & _
                       "FechaEnajenacion = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(61) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
              VCantidades(62) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
           End If
           '***********************************************
           '*     C A L C U L O    D E    S A L D O S     *
           '***********************************************
           '----- Calculo Ajuste Final
           VAjusteFinal = VCantidades(32) - (VCantidades(33) + VCantidades(34))
           '----- Calculo Cartera
           VSaldoFinalCapital = (VCantidades(1) + VCantidades(3) + VCantidades(56)) - VCantidades(5) - VCantidades(9) - VCantidades(27) - VCantidades(42) - VCantidades(44) - VCantidades(59) - VCantidades(61) - VCantidades(71)
           VSaldoFinalInteres = (VCantidades(2) + VCantidades(4) + VCantidades(89) + VCantidades(57)) - (VCantidades(6) + VAjusteFinal) - VCantidades(10) - (VCantidades(31) - VComisionPP) - VCantidades(35) - VCantidades(28) - VCantidades(29) - VCantidades(43) - VCantidades(45) - VCantidades(46) - VCantidades(60) - VCantidades(62) - VCantidades(72) - VCantidades(73)
           '----- Determino Fecha del Saldo Inicial
           VFechaSaldoInicial = VFechaBuscar
       Next IDias
    End If
End Sub

