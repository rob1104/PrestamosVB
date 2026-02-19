VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosCarteraCategoria 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Cartera por Categoría"
   ClientHeight    =   2145
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7500
   Icon            =   "SisCasaEmpeño0208020107.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2145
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
         Picture         =   "SisCasaEmpeño0208020107.frx":030A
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
         Picture         =   "SisCasaEmpeño0208020107.frx":0614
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
            Picture         =   "SisCasaEmpeño0208020107.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020107.frx":34DA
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
Attribute VB_Name = "MBReportesDiariosCarteraCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosCarteraCategoria
'   ARCHIVO     : SisCasaEmpeño0208020107.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: CARTERA POR CATEGORIA
'   FECHA INICIO: 28-FEB-2011
'   FECHA U.MOD.: 04-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCantidades(90) As Double
Dim VCantidades2(90, 7) As Double
Dim VFechaSaldoInicial As String
Dim VAjusteFinal As Double
Dim VAjusteFinalCat(7) As Double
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
Dim VComisionPP(7) As Double
Dim VComisionPPP As Double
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
Dim ICategoria As Integer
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
    For I = 1 To 7
        VSaldoFinalCapitalVV(I) = 0
        VSaldoFinalInteresVV(I) = 0
    Next I
    CalculaSaldos
    '----- Inicializo Cantidades
    For I = 1 To 90: VCantidades(I) = 0: Next I
    For I = 1 To 90
        VCantidades2(I, 1) = 0
        VCantidades2(I, 2) = 0
        VCantidades2(I, 3) = 0
        VCantidades2(I, 4) = 0
        VCantidades2(I, 5) = 0
        VCantidades2(I, 6) = 0
        VCantidades2(I, 7) = 0
    Next I
    For I = 1 To 7: VComisionPP(I) = 0: VAjusteFinalCat(I) = 0: Next I
    '----- Determino Saldos Acumulados
    VCantidades(1) = VSaldoFinalCapitalVV(1) + VSaldoFinalCapitalVV(2) + VSaldoFinalCapitalVV(3) + VSaldoFinalCapitalVV(4) + VSaldoFinalCapitalVV(5) + VSaldoFinalCapitalVV(6) + VSaldoFinalCapitalVV(7)
    VCantidades(2) = VSaldoFinalInteresVV(1) + VSaldoFinalInteresVV(2) + VSaldoFinalInteresVV(3) + VSaldoFinalInteresVV(4) + VSaldoFinalInteresVV(5) + VSaldoFinalInteresVV(6) + VSaldoFinalInteresVV(7)
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteCarteraBUFFER")
    '**********************************
    '*                                *
    '*     CALCULO POR CATEGORIAS     *
    '*                                *
    '**********************************
    For ICategoria = 1 To 7
        '*******************************************
        '*     P A G O S    A C U M U L A D O      *
        '*******************************************
        '----- Obtengo Préstamos Nuevos
        Registros = 18
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 1 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "TipoPrestamo = 'PF' AND " & _
                    "Estatus <> 'CA' AND " & _
                    "Estatus <> 'CI' AND " & _
                    "Estatus <> 'CN' AND " & _
                    "NoCategoria = " & ICategoria & " AND " & _
                    "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(3, ICategoria) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
           VCantidades2(4, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
        End If
        '----- Obtengo Pagos
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 2 / Registros, True
        Set D1 = New ADODB.Recordset
        If PlataformaDATOS = "ACCESS" Then
           Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
                        "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, " & _
                        "SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, " & _
                        "SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                        "SICAEBoletas.Estatus AS EstatusBoleta, SICAEPagosFijos.PAlmacenaje " & _
                 "FROM (SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                       "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        Else
           Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
                        "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, " & _
                        "SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, " & _
                        "SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                        "SICAEBoletas.Estatus AS EstatusBoleta, SICAEPagosFijos.PAlmacenaje " & _
                 "FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                       "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        End If
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Recorro todos los registros seleccionados
           While Not D1.EOF
                 If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
                 Else
                    '----- Obtengo Capital e Interes Recuparado
                    If D1!EstatusPagoFijo = "PT" Then
                       VCantidades2(5, ICategoria) = VCantidades2(5, ICategoria) + Val(Format(D1!Capital, "000000000000.00"))
                       VCantidades2(6, ICategoria) = VCantidades2(6, ICategoria) + Val(Format(D1!InteresCapitalizado, "000000000000.00"))
                       VCantidades2(33, ICategoria) = VCantidades2(33, ICategoria) + D1!Importe
                       VCantidades2(34, ICategoria) = VCantidades2(34, ICategoria) + D1!Capital
                       VCantidades2(35, ICategoria) = VCantidades2(35, ICategoria) + D1!InteresCapitalizado
                    Else
                       VCantidades2(5, ICategoria) = VCantidades2(5, ICategoria) + Val(Format(D1!Capital, "000000000000.00"))
                       VCantidades2(33, ICategoria) = VCantidades2(33, ICategoria) + D1!Importe
                       VCantidades2(34, ICategoria) = VCantidades2(34, ICategoria) + D1!Capital
                    End If
                 End If
                 '----- Siguiente Registro
                 D1.MoveNext
           Wend
        End If
        '----- Obtengo Almacenaje cobrado por Liquidación Total PENALIZACIONES
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 3 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
              "FROM SICAEPagosAcumulados " & _
              "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
              "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEPagosAcumulados.TipoPago = 25 AND " & _
                    "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                   "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                    "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Agrego Comisión por ReEstructura de Préstamo
           VCantidades2(5, ICategoria) = VCantidades2(5, ICategoria) + Val(Format(D1!SumaPago, "000000000000.00"))
           VCantidades2(89, ICategoria) = Val(Format(D1!SumaPago, "000000000000.00"))
        End If
        '----- Obtengo Comisión Proporcional por ReEstructura de Préstamo
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 4 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
              "FROM SICAEPagosAcumulados " & _
              "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
              "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEPagosAcumulados.TipoPago = 2 AND " & _
                    "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                    "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Agrego Comisión por ReEstructura de Préstamo
           VCantidades2(6, ICategoria) = VCantidades2(6, ICategoria) + Val(Format(D1!SumaPago, "000000000000.00"))
           VComisionPP(ICategoria) = Val(Format(D1!SumaPago, "000000000000.00"))
        End If
        '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 5 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.ValorProporcional) AS SumaValorProporcional " & _
              "FROM SICAEBoletasCanceladasVirtual " & _
              "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
              "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "(SICAEBoletasCanceladasVirtual.FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEBoletasCanceladasVirtual.FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Agrego Comisión por Cambio de Plan de Pago
           VCantidades2(6, ICategoria) = VCantidades2(6, ICategoria) + Val(Format(D1!SumaValorProporcional, "000000000000.00"))
        End If
        '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 6 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.ComisionProporcional) AS SumaComisionProporcional " & _
              "FROM SICAEBoletasCambiateTradicional " & _
              "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
              "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "(SICAEBoletasCambiateTradicional.FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEBoletasCambiateTradicional.FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Agrego Comisión por Cambiate a Tradicional
           VCantidades2(6, ICategoria) = VCantidades2(6, ICategoria) + Val(Format(D1!SumaComisionProporcional, "000000000000.00"))
        End If
        '----- Obtengo Cancelación de Comisión por ReEstructura de Préstamo POR DIA
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 7 / Registros, True
        Set D1 = New ADODB.Recordset
        If PlataformaDATOS = "ACCESS" Then
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                 "FROM (SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                               "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                      "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'LV' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        Else
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                 "FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                               "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                      "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'LV' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        End If
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(31, ICategoria) = Val(Format(D1!SumaInteres, "000000000000.00"))
        End If
        '----- Obtengo Cancelación de Comisión por Abono a Capital POR DIA
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 8 / Registros, True
        Set D1 = New ADODB.Recordset
        If PlataformaDATOS = "ACCESS" Then
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                 "FROM (SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                      "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'AC' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        Else
           Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                 "FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                      "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'AC' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        End If
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(36, ICategoria) = Val(Format(D1!SumaInteres, "000000000000.00"))
        End If
        '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 9 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.Prestamo) AS SumaPrestamo, SUM(SICAEBoletasCanceladasVirtual.ComisionReal) AS SumaComisionReal " & _
              "FROM SICAEBoletasCanceladasVirtual " & _
              "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
              "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "(SICAEBoletasCanceladasVirtual.FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEBoletasCanceladasVirtual.FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(27, ICategoria) = Val(Format(D1!SumaPrestamo, "000000000000.00"))
           VCantidades2(28, ICategoria) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
        End If
        '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 10 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.CapitalCancelar) AS SumaCapitalCancelar, SUM(SICAEBoletasCambiateTradicional.ComisionReal) AS SumaComisionReal " & _
              "FROM SICAEBoletasCambiateTradicional " & _
              "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
              "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "(SICAEBoletasCambiateTradicional.FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEBoletasCambiateTradicional.FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(38, ICategoria) = Val(Format(D1!SumaCapitalCancelar, "000000000000.00"))
           VCantidades2(39, ICategoria) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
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
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                       "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'PC' AND " & _
                       "SICAEBoletas.Estatus = 'FA' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        Else
           Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
                 "FROM SICAEMovimientosCaja " & _
                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                 "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                      "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                       "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                       "SICAEPagosFijos.Estatus = 'PC' AND " & _
                       "SICAEBoletas.Estatus = 'FA' AND " & _
                       "SICAEBoletas.NoCategoria = " & ICategoria
        End If
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(29, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
        End If
        '----- Obtengo Adjudicaciones Recuperadas
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 11 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
              "FROM SICAEBoletas " & _
              "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
              "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEBoletas.Estatus = 'EN' AND " & _
                    "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                    "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria & " AND " & _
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
                 VCantidades2(7, ICategoria) = VCantidades2(7, ICategoria) + VCapital
                 VCantidades2(8, ICategoria) = VCantidades2(8, ICategoria) + VInteres
                 '----- Siguiente Registro
                 D1.MoveNext
           Wend
        End If
        '----- Obtengo Adjudicaciones por Cobrar
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 12 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "TipoPrestamo = 'PF' AND " & _
                    "Estatus = 'EN' AND " & _
                    "NoCategoria = " & ICategoria & " AND " & _
                   "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(9, ICategoria) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades2(7, ICategoria)
           VCantidades2(10, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades2(8, ICategoria)
        End If
        '******************************************************
        '*     T R A D I C I O N A L    A C U M U L A D O     *
        '******************************************************
        '----- Obtengo Préstamos Nuevos TOTALES
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 13 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "TipoPrestamo = 'TR' AND " & _
                    "Estatus <> 'CA' AND " & _
                    "Estatus <> 'CI' AND " & _
                    "Estatus <> 'CN' AND " & _
                    "NoCategoria = " & ICategoria & " AND " & _
                   "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(56, ICategoria) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00"))) - VCantidades2(85, ICategoria)
           VCantidades2(57, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades2(86, ICategoria)
        End If
        '----- Obtengo Liquidaciones Normales
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 14 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteresTotal " & _
              "FROM SICAEMovimientosCaja " & _
              "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
              "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEMovimientosCaja.TipoMovimiento = 4 AND " & _
                    "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(59, ICategoria) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
           VCantidades2(60, ICategoria) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
        End If
        '----- Obtengo Liquidaciones por Abono a Cuenta
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 15 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteresTotal " & _
              "FROM SICAEMovimientosCaja " & _
              "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
              "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEMovimientosCaja.TipoMovimiento = 5 AND " & _
                    "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(67, ICategoria) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
           VCantidades2(68, ICategoria) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
        End If
        '----- Obtengo Liquidaciones por Cambiate a Pagos
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 16 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteresTotal " & _
              "FROM SICAEMovimientosCaja " & _
              "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
              "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "SICAEMovimientosCaja.TipoMovimiento = 6 AND " & _
                    "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                    "SICAEBoletas.NoCategoria = " & ICategoria
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(69, ICategoria) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
           VCantidades2(70, ICategoria) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
        End If
        '----- Obtengo Adjudicaciones COMPRA DE ORO
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 17 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "TipoPrestamo = 'TR' AND " & _
                    "Estatus = 'EN' AND " & _
                    "Periodo = 1 AND " & _
                    "NoCategoria = " & ICategoria & " AND " & _
                   "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(87, ICategoria) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
           VCantidades2(88, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
        End If
        '----- Obtengo Adjudicaciones TOTALES
        UpdateStatus NARANJA, "CALCULANDO CARTERA CATEGORIA: " & ICategoria & "  ", Avance, 18 / Registros, True
        Set D1 = New ADODB.Recordset
        Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "TipoPrestamo = 'TR' AND " & _
                    "Estatus = 'EN' AND " & _
                    "NoCategoria = " & ICategoria & " AND " & _
                   "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           VCantidades2(61, ICategoria) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades2(87, ICategoria)
           VCantidades2(62, ICategoria) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades2(88, ICategoria)
        End If
        '----- Calculo Ajuste Final
        VAjusteFinalCat(ICategoria) = VCantidades2(33, ICategoria) - (VCantidades2(34, ICategoria) + VCantidades2(35, ICategoria))
    Next ICategoria
    '*********************************************************
    '*     S U M A R I Z O    P O R    C A T E G O R I A     *
    '*********************************************************
    '***********************
    '*                     *
    '*     CATEGORIA 1     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(3) = VCantidades2(3, 1) + VCantidades2(56, 1)
    VCantidades(4) = VCantidades2(4, 1) + VCantidades2(57, 1)
    '----- Pagos
    VCantidades(20) = VCantidades2(5, 1) + VCantidades2(27, 1) + VCantidades2(38, 1) + VCantidades2(59, 1) + VCantidades2(67, 1) + VCantidades2(69, 1)
    VCantidades(21) = VCantidades2(6, 1) + (VCantidades2(31, 1) - VComisionPP(1)) + VCantidades2(36, 1) + VCantidades2(28, 1) + VCantidades2(39, 1) + VCantidades2(60, 1) + VCantidades2(68, 1) + VCantidades2(70, 1) + VCantidades2(29, 1)
    '----- Adjudicaciones por Cobrar
    VCantidades(40) = VCantidades2(9, 1) + VCantidades2(61, 1)
    VCantidades(41) = VCantidades2(10, 1) + VCantidades2(62, 1)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(42) = VCantidades2(87, 1)
    VCantidades(43) = VCantidades2(88, 1)
    '----- Liquidaciones por Adjudicación
    VCantidades(44) = VCantidades2(44, 1) + VCantidades2(71, 1)
    VCantidades(45) = VCantidades2(45, 1) + VCantidades2(46, 1) + VCantidades2(72, 1) + VCantidades2(73, 1)
    '***********************
    '*                     *
    '*     CATEGORIA 2     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(5) = VCantidades2(3, 2) + VCantidades2(56, 2)
    VCantidades(6) = VCantidades2(4, 2) + VCantidades2(57, 2)
    '----- Pagos
    VCantidades(22) = VCantidades2(5, 2) + VCantidades2(27, 2) + VCantidades2(38, 2) + VCantidades2(59, 2) + VCantidades2(67, 2) + VCantidades2(69, 2)
    VCantidades(23) = VCantidades2(6, 2) + (VCantidades2(31, 2) - VComisionPP(2)) + VCantidades2(36, 2) + VCantidades2(28, 2) + VCantidades2(39, 2) + VCantidades2(60, 2) + VCantidades2(68, 2) + VCantidades2(70, 2) + VCantidades2(29, 2)
    '----- Adjudicaciones por Cobrar
    VCantidades(46) = VCantidades2(9, 2) + VCantidades2(61, 2)
    VCantidades(47) = VCantidades2(10, 2) + VCantidades2(62, 2)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(48) = VCantidades2(87, 2)
    VCantidades(49) = VCantidades2(88, 2)
    '----- Liquidaciones por Adjudicación
    VCantidades(50) = VCantidades2(44, 2) + VCantidades2(71, 2)
    VCantidades(51) = VCantidades2(45, 2) + VCantidades2(46, 2) + VCantidades2(72, 2) + VCantidades2(73, 2)
    '***********************
    '*                     *
    '*     CATEGORIA 3     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(7) = VCantidades2(3, 3) + VCantidades2(56, 3)
    VCantidades(8) = VCantidades2(4, 3) + VCantidades2(57, 3)
    '----- Pagos
    VCantidades(24) = VCantidades2(5, 3) + VCantidades2(27, 3) + VCantidades2(38, 3) + VCantidades2(59, 3) + VCantidades2(67, 3) + VCantidades2(69, 3)
    VCantidades(25) = VCantidades2(6, 3) + (VCantidades2(31, 3) - VComisionPP(3)) + VCantidades2(36, 3) + VCantidades2(28, 3) + VCantidades2(39, 3) + VCantidades2(60, 3) + VCantidades2(68, 3) + VCantidades2(70, 3) + VCantidades2(29, 3)
    '----- Adjudicaciones por Cobrar
    VCantidades(52) = VCantidades2(9, 3) + VCantidades2(61, 3)
    VCantidades(53) = VCantidades2(10, 3) + VCantidades2(62, 3)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(54) = VCantidades2(87, 3)
    VCantidades(55) = VCantidades2(88, 3)
    '----- Liquidaciones por Adjudicación
    VCantidades(56) = VCantidades2(44, 3) + VCantidades2(71, 3)
    VCantidades(57) = VCantidades2(45, 3) + VCantidades2(46, 3) + VCantidades2(72, 3) + VCantidades2(73, 3)
    '***********************
    '*                     *
    '*     CATEGORIA 4     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(9) = VCantidades2(3, 4) + VCantidades2(56, 4)
    VCantidades(10) = VCantidades2(4, 4) + VCantidades2(57, 4)
    '----- Pagos
    VCantidades(26) = VCantidades2(5, 4) + VCantidades2(27, 4) + VCantidades2(38, 4) + VCantidades2(59, 4) + VCantidades2(67, 4) + VCantidades2(69, 4)
    VCantidades(27) = VCantidades2(6, 4) + (VCantidades2(31, 4) - VComisionPP(4)) + VCantidades2(36, 4) + VCantidades2(28, 4) + VCantidades2(39, 4) + VCantidades2(60, 4) + VCantidades2(68, 4) + VCantidades2(70, 4) + VCantidades2(29, 4)
    '----- Adjudicaciones por Cobrar
    VCantidades(58) = VCantidades2(9, 4) + VCantidades2(61, 4)
    VCantidades(59) = VCantidades2(10, 4) + VCantidades2(62, 4)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(60) = VCantidades2(87, 4)
    VCantidades(61) = VCantidades2(88, 4)
    '----- Liquidaciones por Adjudicación
    VCantidades(62) = VCantidades2(44, 4) + VCantidades2(71, 4)
    VCantidades(63) = VCantidades2(45, 4) + VCantidades2(46, 4) + VCantidades2(72, 4) + VCantidades2(73, 4)
    '***********************
    '*                     *
    '*     CATEGORIA 5     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(11) = VCantidades2(3, 5) + VCantidades2(56, 5)
    VCantidades(12) = VCantidades2(4, 5) + VCantidades2(57, 5)
    '----- Pagos
    VCantidades(28) = VCantidades2(5, 5) + VCantidades2(27, 5) + VCantidades2(38, 5) + VCantidades2(59, 5) + VCantidades2(67, 5) + VCantidades2(69, 5)
    VCantidades(29) = VCantidades2(6, 5) + (VCantidades2(31, 5) - VComisionPP(5)) + VCantidades2(36, 5) + VCantidades2(28, 5) + VCantidades2(39, 5) + VCantidades2(60, 5) + VCantidades2(68, 5) + VCantidades2(70, 5) + VCantidades2(29, 5)
    '----- Adjudicaciones por Cobrar
    VCantidades(64) = VCantidades2(9, 5) + VCantidades2(61, 5)
    VCantidades(65) = VCantidades2(10, 5) + VCantidades2(62, 5)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(66) = VCantidades2(87, 5)
    VCantidades(67) = VCantidades2(88, 5)
    '----- Liquidaciones por Adjudicación
    VCantidades(68) = VCantidades2(44, 5) + VCantidades2(71, 5)
    VCantidades(69) = VCantidades2(45, 5) + VCantidades2(46, 5) + VCantidades2(72, 5) + VCantidades2(73, 5)
    '***********************
    '*                     *
    '*     CATEGORIA 6     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(13) = VCantidades2(3, 6) + VCantidades2(56, 6)
    VCantidades(14) = VCantidades2(4, 6) + VCantidades2(57, 6)
    '----- Pagos
    VCantidades(30) = VCantidades2(5, 6) + VCantidades2(27, 6) + VCantidades2(38, 6) + VCantidades2(59, 6) + VCantidades2(67, 6) + VCantidades2(69, 6)
    VCantidades(31) = VCantidades2(6, 6) + (VCantidades2(31, 6) - VComisionPP(6)) + VCantidades2(36, 6) + VCantidades2(28, 6) + VCantidades2(39, 6) + VCantidades2(60, 6) + VCantidades2(68, 6) + VCantidades2(70, 6) + VCantidades2(29, 6)
    '----- Adjudicaciones por Cobrar
    VCantidades(70) = VCantidades2(9, 6) + VCantidades2(61, 6)
    VCantidades(71) = VCantidades2(10, 6) + VCantidades2(62, 6)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(72) = VCantidades2(87, 6)
    VCantidades(73) = VCantidades2(88, 6)
    '----- Liquidaciones por Adjudicación
    VCantidades(74) = VCantidades2(44, 6) + VCantidades2(71, 6)
    VCantidades(75) = VCantidades2(45, 6) + VCantidades2(46, 6) + VCantidades2(72, 6) + VCantidades2(73, 6)
    '***********************
    '*                     *
    '*     CATEGORIA 7     *
    '*                     *
    '***********************
    '----- Préstamos Nuevos
    VCantidades(15) = VCantidades2(3, 7) + VCantidades2(56, 7)
    VCantidades(16) = VCantidades2(4, 7) + VCantidades2(57, 7)
    '----- Pagos
    VCantidades(32) = VCantidades2(5, 7) + VCantidades2(27, 7) + VCantidades2(38, 7) + VCantidades2(59, 7) + VCantidades2(67, 7) + VCantidades2(69, 7)
    VCantidades(33) = VCantidades2(6, 7) + (VCantidades2(31, 7) - VComisionPP(7)) + VCantidades2(36, 7) + VCantidades2(28, 7) + VCantidades2(39, 7) + VCantidades2(60, 7) + VCantidades2(68, 7) + VCantidades2(70, 7) + VCantidades2(29, 7)
    '----- Adjudicaciones por Cobrar
    VCantidades(76) = VCantidades2(9, 7) + VCantidades2(61, 7)
    VCantidades(77) = VCantidades2(10, 7) + VCantidades2(62, 7)
    '----- Adjudicaciones por Compra de Oro
    VCantidades(78) = VCantidades2(87, 7)
    VCantidades(79) = VCantidades2(88, 7)
    '----- Liquidaciones por Adjudicación
    VCantidades(80) = VCantidades2(44, 7) + VCantidades2(71, 7)
    VCantidades(81) = VCantidades2(45, 7) + VCantidades2(46, 7) + VCantidades2(72, 7) + VCantidades2(73, 7)
    '***************************************************
    '*     B U F F E R    D E    I M P R E S I O N     *
    '***************************************************
    '----- Inserto Resultados en el Buffer de Impresión
    Sql = "INSERT INTO ReporteCarteraBUFFER(SaldoInicialCapital, SaldoInicialInteres, PrestamosCapital, PrestamosInteres, PagosCapital, PagosInteres, EnajenacionCapitalRecuperado, EnajenacionInteresRecuperado, EnajenacionCapitalPorCobrar, EnajenacionInteresPorCobrar, VigenteCapital, VigenteInteres, VencidoCapital, VencidoInteres, RCRecargos, RCAlmacenaje, CompraOroPNCapital, CompraOroPNComision, CompraOroENCapital, CompraOroENComision, " & _
          "PNCapitalTradicional, PNInteresTradicional, LICapitalTradicional, LIInteresTradicional, ENCapitalTradicional, ENInteresTradicional, PCCapitalTradicional, PCInteresTradicional, VECapitalTradicional, VEInteresTradicional, ACCapitalTradicional, ACInteresTradicional, Ajuste, InteresORIGINAL, InteresNUEVO, SaldoFinalCapital, SaldoFinalInteres, CancelacionComision, CancelacionPPExpress, CancelacionAbonoCapital, CancelacionCapitalPlanPago, " & _
          "CancelacionComisionPlanPago, CancelacionCapitalCambiateTradicional, CancelacionComisionCambiateTradicional, PagosCapitalLiquidacionEnajenacion, PagosComisionLiquidacionenajenacion, CancelacionComisionLiquidacionEnajenacion, ComisionPagada, PosibleCapitalEnajenar, PosibleComisionEnajenar, CFCapitalTradicional, CFInteresTradicional, PosibleEnajenacionCapitalTR, PosibleEnajenacionInteresTR, PosibleEnajenacionBoletasTR, Cero, LECapitalTradicional, " & _
          "LEComisionPropTradicional, LEComisionRestTradicional, ComisionPagadaTradicional, VigenteCapitalF, VigenteInteresF, VencidoCapitalF, VencidoInteresF, PCCapitalTradicionalF, PCInteresTradicionalF, VECapitalTradicionalF, VEInteresTradicionalF, SaldoInicialCapital01, SaldoInicialInteres01, SaldoInicialCapital02, SaldoInicialInteres02, SaldoInicialCapital03, SaldoInicialInteres03, SaldoInicialCapital04, SaldoInicialInteres04, SaldoInicialCapital05, " & _
          "SaldoInicialInteres05, SaldoInicialCapital06, SaldoInicialInteres06, SaldoInicialCapital07, SaldoInicialInteres07, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, PenalizacionLA01, PenalizacionLA02, PenalizacionLA03, PenalizacionLA04, PenalizacionLA05, PenalizacionLA06, PenalizacionLA07) " & _
          "VALUES(" & VCantidades(1) & ", " & VCantidades(2) & ", " & VCantidades(3) & ", " & VCantidades(4) & ", " & VCantidades(5) & ", " & VCantidades(6) & ", " & VCantidades(7) & ", " & VCantidades(8) & ", " & VCantidades(9) & ", " & VCantidades(10) & ", " & VCantidades(11) & ", " & VCantidades(12) & ", " & VCantidades(13) & ", " & VCantidades(14) & ", " & VAjusteFinalCat(1) & ", " & VAjusteFinalCat(2) & ", " & VAjusteFinalCat(3) & ", " & VAjusteFinalCat(4) & ", " & VAjusteFinalCat(5) & ", " & VAjusteFinalCat(6) & ", " & _
          VCantidades(20) & ", " & VCantidades(21) & ", " & VCantidades(22) & ", " & VCantidades(23) & ", " & VCantidades(24) & ", " & VCantidades(25) & ", " & VCantidades(26) & ", " & VCantidades(27) & ", " & VCantidades(28) & ", " & VCantidades(29) & ", " & VCantidades(30) & ", " & VCantidades(31) & ", " & VCantidades(40) & ", " & VCantidades(41) & ", " & VCantidades(42) & ", " & VCantidades(43) & ", " & VCantidades(44) & ", " & VCantidades(45) & ", " & VCantidades(46) & ", " & VCantidades(47) & ", " & VCantidades(48) & ", " & _
          VCantidades(49) & ", " & VCantidades(50) & ", " & VCantidades(51) & ", " & VCantidades(52) & ", " & VCantidades(53) & ", " & VCantidades(54) & ", " & VCantidades(55) & ", " & VCantidades(56) & ", " & VCantidades(57) & ", " & VCantidades(58) & ", " & VCantidades(59) & ", " & VCantidades(60) & ", " & VCantidades(61) & ", " & VCantidades(62) & ", " & VCantidades(63) & ", " & VCantidades(64) & ", " & VCantidades(65) & ", " & VCantidades(66) & ", " & VCantidades(67) & ", " & VCantidades(68) & ", " & VCantidades(69) & ", " & _
          VCantidades(70) & ", " & VCantidades(71) & ", " & VCantidades(72) & ", " & VCantidades(73) & ", " & VCantidades(74) & ", " & VCantidades(75) & ", " & VSaldoFinalCapitalVV(1) & ", " & VSaldoFinalInteresVV(1) & ", " & VSaldoFinalCapitalVV(2) & ", " & VSaldoFinalInteresVV(2) & ", " & VSaldoFinalCapitalVV(3) & ", " & VSaldoFinalInteresVV(3) & ", " & VSaldoFinalCapitalVV(4) & ", " & VSaldoFinalInteresVV(4) & ", " & VSaldoFinalCapitalVV(5) & ", " & VSaldoFinalInteresVV(5) & ", " & VSaldoFinalCapitalVV(6) & ", " & VSaldoFinalInteresVV(6) & ", " & _
          VSaldoFinalCapitalVV(7) & ", " & VSaldoFinalInteresVV(7) & ", " & VCantidades(15) & ", " & VCantidades(16) & ", " & VCantidades(32) & ", " & VCantidades(33) & ", " & VCantidades(76) & ", " & VCantidades(77) & ", " & VCantidades(78) & ", " & VCantidades(79) & ", " & VCantidades(80) & ", " & VCantidades(81) & ", " & VAjusteFinalCat(7) & ", " & VCantidades2(89, 1) & ", " & VCantidades2(89, 2) & ", " & VCantidades2(89, 3) & ", " & VCantidades2(89, 4) & ", " & VCantidades2(89, 5) & ", " & VCantidades2(89, 6) & ", " & VCantidades2(89, 7) & ")"
    SBUFFER.Execute (Sql)
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCarteraBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       '----- Reporte de Cartera por Categoría
       SCRParametro = "": SCROrden = 0
       VCRParametros = 9
       VCRReporte = "Sicae0208020107.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "CARTERA POR CATEGORIA"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaCartera": CRParametros(8) = "RANGO DE FECHAS DE: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " A " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "FechaSaldo": CRParametros(9) = IIf(VFechaSaldoInicial = "N", " ", Format(Format(Mid(VFechaSaldoInicial, 7, 2) + "/" + Mid(VFechaSaldoInicial, 5, 2) + "/" + Mid(VFechaSaldoInicial, 1, 4), "dd-mmm-yyyy"), ">"))
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: CARTERA POR CATEGORIA"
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
    VSaldoFinalCapitalVV(1) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 1)
    VSaldoFinalCapitalVV(2) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 2)
    VSaldoFinalCapitalVV(3) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 3)
    VSaldoFinalCapitalVV(4) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 4)
    VSaldoFinalCapitalVV(5) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 5)
    VSaldoFinalCapitalVV(6) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 6)
    VSaldoFinalCapitalVV(7) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 7)
    VSaldoFinalInteresVV(1) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 1)
    VSaldoFinalInteresVV(2) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 2)
    VSaldoFinalInteresVV(3) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 3)
    VSaldoFinalInteresVV(4) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 4)
    VSaldoFinalInteresVV(5) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 5)
    VSaldoFinalInteresVV(6) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 6)
    VSaldoFinalInteresVV(7) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"), 7)
    '----- Calculo Días de Funcionamiento de la Sucursal
    Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
    VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "yyyymmdd")
    '----- Valido si la Fecha de la Cartera es MENOR a la Fecha de Corte de la Cartera
    If CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) <= CDate(VFechaCorte) Then
       '----- Determino Fecha de Saldo Inicial
       VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "yyyymmdd")
       '----- Obtengo Saldo Inicial de Capital según Registro
       VSaldoFinalCapitalVV(1) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 1)
       VSaldoFinalCapitalVV(2) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 2)
       VSaldoFinalCapitalVV(3) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 3)
       VSaldoFinalCapitalVV(4) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 4)
       VSaldoFinalCapitalVV(5) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 5)
       VSaldoFinalCapitalVV(6) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 6)
       VSaldoFinalCapitalVV(7) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 7)
       VSaldoFinalInteresVV(1) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 1)
       VSaldoFinalInteresVV(2) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 2)
       VSaldoFinalInteresVV(3) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 3)
       VSaldoFinalInteresVV(4) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 4)
       VSaldoFinalInteresVV(5) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 5)
       VSaldoFinalInteresVV(6) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 6)
       VSaldoFinalInteresVV(7) = DameSaldoFinalInteresCartera(NoSucursalGLOBAL, VFechaSaldoInicial, 7)
    Else
       '----- Recorro todos los Días necesarios
       For IDias = 1 To Registros
           '----- Barra de Avance
           If Registros <> 0 Then
              UpdateStatus NARANJA, "CALCULANDO SALDOS  ", Avance, IDias / Registros, True
           End If
           '----- Calculo Saldos por Categoría
           For ICategoria = 1 To 7
                '----- Inicializo Cantidades
                For I = 1 To 90: VCantidades(I) = 0: Next I
                VComisionPPP = 0
                '----- Determio Fecha
                VFechaBuscar = Format(CDate(VFechaCorte) + IDias, "yyyymmdd")
                VCantidades(1) = VSaldoFinalCapitalVV(ICategoria)
                VCantidades(2) = VSaldoFinalInteresVV(ICategoria)
                '*********************
                '*     P A G O S     *
                '*********************
                '----- Obtengo Préstamos Nuevos
                Set D1 = New ADODB.Recordset
                Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                      "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "TipoPrestamo = 'PF' AND " & _
                            "Estatus <> 'CA' AND " & _
                            "Estatus <> 'CI' AND " & _
                            "Estatus <> 'CN' AND " & _
                            "FechaBoleta = '" & VFechaBuscar & "' AND " & _
                            "NoCategoria = " & ICategoria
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
                               "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                Else
                   Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
                         "FROM SICAEMovimientosCaja " & _
                         "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                         "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                         "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                               "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                               "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                               "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                               "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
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
                '----- Obtengo Comisión Proporcional por ReEstructura de Préstamo
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
                      "FROM SICAEPagosAcumulados " & _
                      "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
                      "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEPagosAcumulados.TipoPago = 2 AND " & _
                            "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                            "SICAEPagosAcumulados.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   '----- Agrego Comisión por ReEstructura de Préstamo
                   VCantidades(6) = VCantidades(6) + Val(Format(D1!SumaPago, "000000000000.00"))
                   VComisionPPP = Val(Format(D1!SumaPago, "000000000000.00"))
                End If
                '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.ValorProporcional) AS SumaValorProporcional " & _
                      "FROM SICAEBoletasCanceladasVirtual " & _
                      "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
                      "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEBoletasCanceladasVirtual.FechaCancelada = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   '----- Agrego Comisión por Cambio de Plan de Pago
                   VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaValorProporcional), 0, Val(Format(D1!SumaValorProporcional, "000000000000.00")))
                End If
                '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.ComisionProporcional) AS SumaComisionProporcional " & _
                      "FROM SICAEBoletasCambiateTradicional " & _
                      "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
                      "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEBoletasCambiateTradicional.FechaCambiate = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   '----- Agrego Comisión por Cambiate a Tradicional
                   VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaComisionProporcional), 0, Val(Format(D1!SumaComisionProporcional, "000000000000.00")))
                End If
                '----- Obtengo Cancelación de Comisión por Liquidación Anticipada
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
                               "SICAEBoletas.Estatus = 'FA' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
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
                               "SICAEBoletas.Estatus = 'FA' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                End If
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(29) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                End If
                '----- Obtengo Almacenaje Cobrado en Liquidación Total como PENALIZACION
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
                      "FROM SICAEPagosAcumulados " & _
                      "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
                      "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEPagosAcumulados.TipoPago = 25 AND " & _
                            "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                            "SICAEPagosAcumulados.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                   VCantidades(89) = IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                End If
                '----- Obtengo Cancelación de Comisión por ReEstructura de Préstamo
                Set D1 = New ADODB.Recordset
                If PlataformaDATOS = "ACCESS" Then
                   Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                         "FROM (SICAEMovimientosCaja " & _
                         "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                         "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                         "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                               "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                               "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                               "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                               "SICAEPagosFijos.Estatus = 'LV' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                Else
                   Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                         "FROM SICAEMovimientosCaja " & _
                         "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                         "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                         "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                               "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                               "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                               "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                               "SICAEPagosFijos.Estatus = 'LV' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                End If
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(31) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                End If
                '----- Obtengo Cancelación de Comisión por Abono a Capital
                Set D1 = New ADODB.Recordset
                If PlataformaDATOS = "ACCESS" Then
                   Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                         "FROM (SICAEMovimientosCaja " & _
                         "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                       "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                         "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                    "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                         "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                               "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                               "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                               "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                               "SICAEPagosFijos.Estatus = 'AC' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                Else
                   Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                         "FROM SICAEMovimientosCaja " & _
                         "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                       "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                         "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                    "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                         "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                               "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                               "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                               "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                               "SICAEPagosFijos.Estatus = 'AC' AND " & _
                               "SICAEBoletas.NoCategoria = " & ICategoria
                End If
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(35) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                End If
                '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.Prestamo) AS SumaPrestamo, SUM(SICAEBoletasCanceladasVirtual.ComisionReal) AS SumaComisionReal " & _
                      "FROM SICAEBoletasCanceladasVirtual " & _
                      "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
                      "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEBoletasCanceladasVirtual.FechaCancelada = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(27) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
                   VCantidades(28) = IIf(IsNull(D1!SumaComisionReal), 0, Val(Format(D1!SumaComisionReal, "000000000000.00")))
                End If
                '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.CapitalCancelar) AS SumaCapitalCancelar, SUM(SICAEBoletasCambiateTradicional.ComisionReal) AS SumaComisionReal " & _
                      "FROM SICAEBoletasCambiateTradicional " & _
                      "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
                      "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEBoletasCambiateTradicional.FechaCambiate = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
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
                            "SICAEBoletas.FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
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
                            "FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                            "NoCategoria = " & ICategoria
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
                            "FechaBoleta = '" & VFechaBuscar & "' AND " & _
                            "NoCategoria = " & ICategoria
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   VCantidades(56) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
                   VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                End If
                '----- Obtengo Liquidaciones NORMALES, por ABONO A CAPITAL y por CAMBIATE A PAGOS
                Set D1 = New ADODB.Recordset
                Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteresTotal " & _
                      "FROM SICAEMovimientosCaja " & _
                      "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                 "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                      "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                            "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                            "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                            "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                            "SICAEBoletas.NoCategoria = " & ICategoria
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
                            "FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                            "NoCategoria = " & ICategoria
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
                VSaldoFinalCapitalVV(ICategoria) = (VCantidades(1) + VCantidades(3) + VCantidades(56)) - VCantidades(5) - VCantidades(9) - VCantidades(27) - VCantidades(42) - VCantidades(44) - VCantidades(59) - VCantidades(61) - VCantidades(71)
                VSaldoFinalInteresVV(ICategoria) = (VCantidades(2) + VCantidades(4) + VCantidades(57)) - (VCantidades(6) + VAjusteFinal) - VCantidades(10) - (VCantidades(31) - VComisionPPP) - VCantidades(35) - VCantidades(28) - VCantidades(29) - VCantidades(43) - VCantidades(45) - VCantidades(46) - VCantidades(60) - VCantidades(62) - VCantidades(72) - VCantidades(73)
                '----- Determino Fecha del Saldo Inicial
                VFechaSaldoInicial = VFechaBuscar
           Next ICategoria
       Next IDias
    End If
End Sub

