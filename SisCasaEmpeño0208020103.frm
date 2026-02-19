VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosCartera 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Cartera"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8325
   Icon            =   "SisCasaEmpeño0208020103.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   8325
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   8235
      Begin VB.CheckBox Transmision 
         Caption         =   "Transmitir a Servidor Central como CARTERA definitiva del Día"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   315
         Left            =   120
         TabIndex        =   8
         Top             =   1380
         Visible         =   0   'False
         Width           =   6315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   4620
         TabIndex        =   6
         Top             =   300
         Width           =   795
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2580
         Picture         =   "SisCasaEmpeño0208020103.frx":030A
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
         Left            =   1320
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
      Begin VB.Label Label4 
         Caption         =   "Días para Adjudicar:"
         Height          =   195
         Left            =   3060
         TabIndex        =   7
         Top             =   360
         Width           =   1635
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Cartera:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   5
         Top             =   360
         Width           =   1155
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
      ScaleWidth      =   8175
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1800
      Width           =   8235
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   1535
      ButtonWidth     =   2937
      ButtonHeight    =   1376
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
      Left            =   780
      Top             =   3660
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
            Picture         =   "SisCasaEmpeño0208020103.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020103.frx":31D0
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
Attribute VB_Name = "MBReportesDiariosCartera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosCartera
'   ARCHIVO     : SisCasaEmpeño0208020103.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: CARTERA
'   FECHA INICIO: 28-FEB-2011
'   FECHA U.MOD.: 04-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasEnajenar As Double
Dim VCantidades(100) As Double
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
Dim FEnajena25 As String
Dim VPrestamoTradicional As Double
Dim VInteresTradicional As Double
Dim VBoletasTradicional As Integer
Dim VFechaCorte As String
Dim FolioSiguiente As Long
Dim VCapitalAdjudicacion01 As Double
Dim VInteresAdjudicacion01 As Double
Dim VCapitalAdjudicacion02 As Double
Dim VInteresAdjudicacion02 As Double
Dim VSaldoCaja As Double
Dim VGastosPendientes As Double
Dim VGastosCartera As Double
Dim VEntradaPrestamo As Double
Dim VRecargosFinal As Double
Dim VAlmacenajeFinal As Double
Dim VVentasFinal As Double
Dim VAbonitosFinal As Double
Dim VComprasFinal As Double
Dim VVencidosCapitalPF25 As Double
Dim VVencidosComisionPF25 As Double
Dim VVencidosCapitalTR25 As Double
Dim VVencidosComisionTR25 As Double
Dim VSCInicio As String
Dim VSCFinal As String
Dim VSCFechaInicial As String
Dim VSCFechaFinal As String
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Campo(Index).Text = ValorFirst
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
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Pongo por Default Días para Adjudicar
    Campo(0).Text = VDiasEnajenar
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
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
    CatFechas(0).Enabled = False
    Campo(0).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Campo(0).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '***********************************************************************
    '*                                                                     *
    '*     CALCULO LOS SALDOS INICIALES DESDE EL INICIO DE LA SUCURSAL     *
    '*                                                                     *
    '***********************************************************************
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
           For I = 1 To 100: VCantidades(I) = 0: Next I
           VComisionPP = 0
           '----- Determio Fecha
           VFechaBuscar = Format(CDate(VFechaCorte) + IDias, "yyyymmdd")
           VCantidades(1) = VSaldoFinalCapital
           VCantidades(2) = VSaldoFinalInteres
           '*********************
           '*                   *
           '*     P A G O S     *
           '*                   *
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
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, ISNULL(SICAEPagosFijos.Estatus, 'AC') AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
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
      "LEFT JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
      "JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
      "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
            "(SICAEMovimientosCaja.TipoMovimiento = 2 OR SICAEMovimientosCaja.TipoMovimiento = 3) AND " & _
            "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
            "SICAEMovimientosCaja.Estatus = 'A' AND " & _
            "(SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') OR SICAEPagosFijos.Estatus IS NULL)"
           End If
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Recorro todos los registros seleccionados
              While Not D1.EOF
                    If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
                    Else
                       '----- Obtengo Capital e Interes Recuperado
                       If D1!EstatusPagoFijo = "PT" Then
                          VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
                          VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                          VCantidades(32) = VCantidades(32) + D1!Importe
                          VCantidades(33) = VCantidades(33) + D1!capital
                          VCantidades(34) = VCantidades(34) + D1!InteresCapitalizado
                       Else
                          VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
                          VCantidades(32) = VCantidades(32) + D1!Importe
                          VCantidades(33) = VCantidades(33) + D1!capital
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
           '----- Obtengo Comisión de Liquidación Total tratada como TRADICIONAL
           '----- para RESTARSE a la Cancelación de Comisión por Liquidación Total
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPago = 7 AND " & _
                       "Estatus = 'A' AND " & _
                       "FechaMovimiento = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VCantidades(29) = VCantidades(29) - IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
              VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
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
                    VCapital = IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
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
           '*                               *
           '*     T R A D I C I O N A L     *
           '*                               *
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
           '*****************************************************
           '*                                                   *
           '*     PENALIZACIONES POR LIQUIDACION ANTICIPADA     *
           '*                                                   *
           '*****************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPago = 25 AND " & _
                       "Estatus = 'A' AND " & _
                       "FechaMovimiento = '" & VFechaBuscar & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Agrego Penalización por Liquidación Anticipada
              VCantidades(89) = Val(Format(D1!SumaPago, "000000000000.00"))
           End If
           '***********************************************
           '*                                             *
           '*     C A L C U L O    D E    S A L D O S     *
           '*                                             *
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
    '----- Inicializo Cantidades
    For I = 1 To 100: VCantidades(I) = 0: Next I
    VAjusteFinal = 0: VAjusteFinalACUMULADO = 0: VComisionPP = 0: VComisionAcumuladaPP = 0
    '----- Calculo Fecha - Días para Adjudicar
    FEnajena = Format(CDate(Fecha(0).Text) - Val(Campo(0).Text), "yyyymmdd")
    FEnajena25 = Format(CDate(Fecha(0).Text) - 25, "yyyymmdd")
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteCarteraBUFFER")
    '************************************
    '*                                  *
    '*     Calculo de Datos por Día     *
    '*                                  *
    '************************************
    VCantidades(1) = VSaldoFinalCapital
    VCantidades(2) = VSaldoFinalInteres
    '*********************
    '*                   *
    '*     P A G O S     *
    '*                   *
    '*********************
    '----- Obtengo Préstamos Nuevos
    Registros = 39
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 1 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "FechaBoleta = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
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
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                   VCantidades(5) = VCantidades(5) + Val(Format(D1!capital, "000000000000.00"))
                   VCantidades(6) = VCantidades(6) + Val(Format(D1!InteresCapitalizado, "000000000000.00"))
                   VCantidades(33) = VCantidades(33) + D1!Importe
                   VCantidades(34) = VCantidades(34) + D1!capital
                   VCantidades(35) = VCantidades(35) + D1!InteresCapitalizado
                Else
                   VCantidades(5) = VCantidades(5) + Val(Format(D1!capital, "000000000000.00"))
                   VCantidades(33) = VCantidades(33) + D1!Importe
                   VCantidades(34) = VCantidades(34) + D1!capital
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
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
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
                "FechaCancelada = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                "FechaCambiate = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SImportePagado), 0, Val(Format(D1!SImportePagado, "000000000000.00")))
    End If
    '----- Obtengo Cancelación de Comisión por ReEstructura Préstamo POR DIA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 8 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'LV'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(31) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por Abono a Capital POR DIA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 9 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'AC'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(36) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 10 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(27) = Val(Format(D1!SumaPrestamo, "000000000000.00"))
       VCantidades(28) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 11 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalCancelar) AS SumaCapitalCancelar, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCambiate = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(38) = Val(Format(D1!SumaCapitalCancelar, "000000000000.00"))
       VCantidades(39) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Adjudicaciones Recuperadas
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 12 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe FROM SICAEBoletas " & _
          "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.Estatus = 'EN' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                "SICAEBoletas.FechaEnajenacion = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Obtengo Capital, Interes e Importe del Pago
             VCapital = IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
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
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 13 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus = 'EN' AND " & _
                "FechaEnajenacion = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(9) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(7)
       VCantidades(10) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(8)
    End If
    '*********************************
    '*                               *
    '*     T R A D I C I O N A L     *
    '*                               *
    '*********************************
    '----- Obtengo Préstamos Nuevos COMPRA DE ORO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 14 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "Periodo = 1 AND " & _
                "FechaBoleta = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(85) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(86) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Préstamos Nuevos TOTALES
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 15 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "FechaBoleta = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(56) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00"))) - VCantidades(85)
       VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(86)
    End If
    '----- Obtengo Liquidaciones Normales
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 16 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 4 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(59) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(60) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If
    '----- Obtengo Liquidaciones por Abono a Cuenta
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 17 / Registros, True
    
    
    
    
    
    
    
    
    
    
' ERROR DE PAGINA 2
    
    
    
    Set D1 = New ADODB.Recordset
Sql = "SELECT Sum(m.TotalPagado + (case when 1=1 then 0 when (b.periodo - abs(datediff(d, t.fechavencimiento, m.fechamovimiento))) between 0 and 15 then t.interes/2.0 when (b.periodo - abs(datediff(d, t.fechavencimiento, m.fechamovimiento))) between 16 and 21 then t.interes/4.0 else 0 end) - (m.RecargosNormal + m.InteresTotal) + ISNULL(a.Importe, 0)) AS SumaPrestamo, Sum(m.InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja AS m " & _
        "JOIN SICAEBoletasTradicional AS t ON t.Folio = m.Folio AND t.Refrendo = m.NoPago AND t.Estatus = 'AC' AND m.NoSucursal = t.NoSucursal " & _
        "JOIN SICAEBoletas AS b ON b.Folio = t.Folio AND b.NoSucursal = t.NoSucursal " & _
        "LEFT JOIN SICAEAbonitos a " & _
    "ON a.FolioBoleta=m.Folio AND a.NoSucursal=m.NoSucursal AND m.FechaMovimiento=a.FechaAplicacion AND a.Aplicado='si'" & _
      "WHERE m.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
            "(m.TipoMovimiento = 5 OR (t.Estatus = 'AC' AND m.TipoMovimiento = 3)) AND " & _
            "m.Estatus = 'A' AND " & _
            "m.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(67) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(68) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If



















    '----- Obtengo Liquidaciones por Cambiate a Fijos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 18 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 6 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(69) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(70) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
    End If
    '----- Obtengo Adjudicaciones COMPRA DE ORO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 19 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'EN' AND " & _
                "Periodo = 1 AND " & _
                "FechaEnajenacion = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(87) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
       VCantidades(88) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Adjudicaciones TOTALES
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 20 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'EN' AND " & _
                "FechaEnajenacion = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(61) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(87)
       VCantidades(62) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(88)
    End If
    '----- Obtengo Refrendos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 21 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 3 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(58) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
    End If
    '----- Notas de Crédito por Refrendos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 22 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SumaImporte FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR REFRENDO' AND " & _
                "Estatus = 'A' AND " & _
                "FechaNota = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(58) = VCantidades(58) - IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
    End If
    '*********************************************
    '*                                           *
    '*     Calculo de Vigente y Vencido PAGOS    *
    '*                                           *
    '*********************************************
    '----- Obtengo Universo de Pagos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 23 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Interes) AS SumaInteres, SUM(SICAEBoletas.Prestamo) AS SumaPrestamo " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus <> 'CA' AND " & _
                "SICAEBoletas.Estatus <> 'CN' AND " & _
                "SICAEBoletas.Estatus <> 'CI'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(80) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(81) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Vencido Total
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 24 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEPagosFijos.Interes) AS SumaInteres, SUM(SICAEPagosFijos.Capital) AS SumaCapital " & _
          "FROM SICAEPagosFijos " & _
          "WHERE SICAEPagosFijos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosFijos.FechaVencimiento < '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosFijos.Estatus = 'PE'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(13) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
       VCantidades(14) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Vencido a más de 25 días
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 25 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEPagosFijos.Interes) AS SumaInteres, SUM(SICAEPagosFijos.Capital) AS SumaCapital " & _
          "FROM SICAEPagosFijos " & _
          "WHERE SICAEPagosFijos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosFijos.FechaVencimiento < '" & FEnajena25 & "' AND " & _
                "SICAEPagosFijos.Estatus = 'PE'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VVencidosCapitalPF25 = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
       VVencidosComisionPF25 = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Obtengo Comisión Proporcional por ReEstructura Préstamo ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 26 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 2 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por ReEstructura Préstamo
       VCantidades(16) = VCantidades(16) + Val(Format(D1!SumaPago, "000000000000.00"))
       VComisionAcumuladaPP = VComisionAcumuladaPP + Val(Format(D1!SumaPago, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 27 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SumaValorProporcional FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambio de Plan de Pago
       VCantidades(16) = VCantidades(16) + Val(Format(D1!SumaValorProporcional, "000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambiate a Tradicional ACUMULADO Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 28 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SumaComisionProporcional FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCambiate <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Comisión por Cambiate a Tradicional
       VCantidades(16) = VCantidades(16) + Val(Format(D1!SumaComisionProporcional, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por Liquidación Total ACUMULADA Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 29 / Registros, True
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEBoletas.Estatus = 'FA'"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(30) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Comisión por ReEstructura Préstamo ACUMULADA Vigente
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 30 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'LV'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(74) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Determino Comisión de ReEstructura Préstamo sin Comisión
    VCantidades(74) = VCantidades(74) - VComisionAcumuladaPP
    '----- Obtengo Cancelación de Comisión por Abono a Capital ACUMULADA
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 31 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio And SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEPagosFijos.Estatus = 'AC'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(37) = Val(Format(D1!SumaInteres, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago ACUMULADO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 32 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SumaPrestamo, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(25) = Val(Format(D1!SumaPrestamo, "000000000000.00"))
       VCantidades(26) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '----- Obtengo Cancelación de Capital y Comisión por Cambiate a Tradicional ACUMULADO
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 33 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalCancelar) AS SumaCapitalCancelar, Sum(ComisionReal) AS SumaComisionReal FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCambiate <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(40) = Val(Format(D1!SumaCapitalCancelar, "000000000000.00"))
       VCantidades(41) = Val(Format(D1!SumaComisionReal, "000000000000.00"))
    End If
    '***************************************************
    '*                                                 *
    '*     Calculo de Vigente y Vencido TRADICIONAL    *
    '*                                                 *
    '***************************************************
    '*************************
    '*                       *
    '*     V I G E N T E     *
    '*                       *
    '*************************
    '------ Calculo Todas las Boletas Vigentes
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 34 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Prestamo) AS SumaPrestamo, SUM(SICAEBoletas.Interes) AS SumaInteres " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus NOT IN ('CA','CN','CI') AND " & _
                "SICAEBoletas.TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(63) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(64) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Sumo Enanejaciones y Liquidaciones por Adjudicación
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 35 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEBoletas.Prestamo) AS SumaPrestamo, SUM(SICAEBoletas.Interes) AS SumaInteres " & _
          "FROM SICAEBoletas " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.FechaEnajenacion <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.Estatus IN ('EN','FE') AND " & _
                "SICAEBoletas.TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(63) = VCantidades(63) - IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(64) = VCantidades(64) - IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '----- Sumo Liquidaciones, Abonos a Capital y Cambios a Pagos
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 36 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteres " & _
          "FROM SICAEMovimientosCaja " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEMovimientosCaja.TipoPrestamo = 'TR' AND " & _
                "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6)"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(63) = VCantidades(63) - IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VCantidades(64) = VCantidades(64) - IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '*************************
    '*                       *
    '*     V E N C I D O     *
    '*                       *
    '*************************
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 37 / Registros, True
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
    '*****************************************************
    '*                                                   *
    '*     PENALIZACIONES POR LIQUIDACION ANTICIPADA     *
    '*                                                   *
    '*****************************************************
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 38 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SUM(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 25 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Agrego Penalización por Liquidación Anticipada
       VCantidades(89) = Val(Format(D1!SumaPago, "000000000000.00"))
    End If
    '*****************************************************************
    '*                                                               *
    '*     V E N C I D O     A    M A S    D E    2 5    D I A S     *
    '*                                                               *
    '*****************************************************************
    UpdateStatus NARANJA, "CALCULANDO CARTERA  ", Avance, 39 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Capital) AS SumaPrestamo, Sum(Interes) AS SumaInteres FROM SICAEBoletasTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'PE' AND " & _
                "FechaVencimiento < '" & FEnajena25 & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VVencidosCapitalTR25 = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
       VVencidosComisionTR25 = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
    End If
    '**************************************************
    '*                                                *
    '*     Obtengo Pagos Totalizados y Acumulados     *
    '*                                                *
    '**************************************************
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
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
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
             UpdateStatus NARANJA, "CALCULO PAGOS  ", Avance, Contador / Registros, True
             '----- Valido Estatus de Boleta y de Pagos
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                If D1!EstatusPagoFijo = "PT" Then
                   VCantidades(15) = VCantidades(15) + Val(Format(D1!capital, "000000000000.00"))
                   VCantidades(16) = VCantidades(16) + Val(Format(D1!InteresCapitalizado, "000000000000.00"))
                   VAjusteFinalACUMULADO = VAjusteFinalACUMULADO + (D1!Importe - (D1!capital + D1!InteresCapitalizado))
                Else
                   VCantidades(15) = VCantidades(15) + Val(Format(D1!capital, "000000000000.00"))
                   VAjusteFinalACUMULADO = VAjusteFinalACUMULADO + (D1!Importe - D1!capital)
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************
    '*                                   *
    '*     Calculo de Adjudicaciones     *
    '*                                   *
    '*************************************
    VCapitalAdjudicacion02 = 0
    VInteresAdjudicacion02 = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT DISTINCT FechaEnajenacion FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "FechaEnajenacion <> ' ' AND " & _
                "FechaEnajenacion <= '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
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
             UpdateStatus NARANJA, "CALCULO DE ADJUDICACIONES  ", Avance, Contador / Registros, True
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
                      VCapital = IIf(IsNull(D2!capital), 0, Val(Format(D2!capital, "000000000000.00")))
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
             '----- Obtengo Adjudicaciones por Cobrar QUINCE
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
    VCantidades(23) = VCapitalAdjudicacion02
    VCantidades(24) = VInteresAdjudicacion02
    '*******************************************************
    '*                                                     *
    '*     Calculo de Posibles Adjudicaciones de Pagos     *
    '*                                                     *
    '*******************************************************
    Set D1 = New ADODB.Recordset
    Avance.Cls
    '----- Selecciono Todos los Folios Vigentes
    Sql = "SELECT * FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus = 'PE' " & _
          "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       VCapitalCobrado = 0: VInteresCobrado = 0: VPrestamo = 0: VInteres = 0: VBoletas = 0
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "POSIBLE ADJUDICACION PAGOS  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha de Vencimiento para Adjudicación
             VFechaVencimiento = DameFechaVencimientoAdjudicacionFijos(NoSucursalGLOBAL, D1!folio)
             If Len(Trim(VFechaVencimiento)) <> 0 Then
                '----- Valido si la Boleta tiene Plazo
                VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, D1!folio)
                If VFechaPlazo <> "N" Then
                   If CDate(VFechaPlazo) >= CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) Then
                      VPlazo = "S"
                   Else
                      VPlazo = "N"
                   End If
                Else
                   VPlazo = "N"
                End If
                '----- Valido Días Vencidos
                If VPlazo = "N" Then
                   VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")), CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")))
                   If VDiasVencidos >= Val(Campo(0).Text) Then
                      '----- Obtengo Capital Cobrado
                      InteresPASO = 0: ImportePASO = 0: PagosPASO = 0: AjustePASO = 0
                      VCapitalCobrado = VCapitalCobrado + DameCapitalCobradoPT(NoSucursalGLOBAL, D1!folio)
                      '----- Obtengo Interes Cobrado
                      VInteresCobrado = VInteresCobrado + InteresPASO
                      '----- Obtengo Prestamo
                      VPrestamo = VPrestamo + D1!Prestamo
                      '----- Obtengo Interes
                      VInteres = VInteres + D1!Interes
                      '----- Sumarizo Boletas
                      VBoletas = VBoletas + 1
                   End If
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************************************
    '*                                                           *
    '*     Calculo de Posibles Adjudicaciones de Tradicional     *
    '*                                                           *
    '*************************************************************
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Vigentes
    Sql = "SELECT * FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus = 'PE' " & _
          "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       VPrestamoTradicional = 0: VInteresTradicional = 0: VBoletasTradicional = 0
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "POSIBLE ADJUDICACION TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha de Vencimiento para Adjudicación
             VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, D1!folio)
             If Len(Trim(VFechaVencimiento)) <> 0 Then
                '----- Valido si la Boleta tiene Plazo
                VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, D1!folio)
                If VFechaPlazo <> "N" Then
                   If CDate(VFechaPlazo) >= CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) Then
                      VPlazo = "S"
                   Else
                      VPlazo = "N"
                   End If
                Else
                   VPlazo = "N"
                End If
                '----- Valido Días Vencidos
                If VPlazo = "N" Then
                   VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")), CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")))
                   If VDiasVencidos >= Val(Campo(0).Text) Then
                      '----- Obtengo Prestamo
                      VPrestamoTradicional = VPrestamoTradicional + D1!Prestamo
                      '----- Obtengo Interes
                      VInteresTradicional = VInteresTradicional + D1!Interes
                      '----- Sumarizo Boletas
                      VBoletasTradicional = VBoletasTradicional + 1
                   End If
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Calculo Cartera VIGENTE por Cobrar PAGOS
    VCantidades(11) = VCantidades(80) - VCantidades(13) - VCantidades(15) - VCantidades(25) - VCantidades(40) - VCantidades(47) - VCantidades(23)
    VCantidades(12) = VCantidades(81) - VCantidades(14) - (VCantidades(16) + VAjusteFinalACUMULADO) - VCantidades(26) - VCantidades(30) - VCantidades(74) - VCantidades(37) - VCantidades(41) - VCantidades(48) - VCantidades(49) - VCantidades(24)
    '----- Calculo Ajuste Final
    VAjusteFinal = VCantidades(33) - (VCantidades(34) + VCantidades(35))
    '----- Obtengo Saldo Final de Caja
    VSaldoCaja = DameSaldoFinalCORPORATIVO(Fecha(0).Text)
    '----- Obtengo Gastos Generales Pendientes de PAGO
    VGastosPendientes = DameGastosPendientes(Fecha(0).Text, " <> 35 ")
    '----- Obtengo Gastos Generales Pendientes de PAGO
    VGastosCartera = DameGastosPendientes(Fecha(0).Text, " = 35 ")
    '----- Obtengo Entradas a Caja PRESTAMOS
    VEntradaPrestamo = DameEntradasPrestamos(Fecha(0).Text, " = 36 ")
    '----- Obtengo Período de Salidas de Cartera
    VSCFechaInicial = DameFechaInicialSalidasCartera(VSCInicio, Fecha(0).Text)
    VSCFechaFinal = DameFechaFinalSalidasCartera(VSCFinal, Fecha(0).Text)
    '----- Obtengo Recargos de Período
    VRecargosFinal = DameRecargosSalidaCartera(VSCFechaInicial, VSCFechaFinal)
    '----- Obtengo Almacenaje de Perído
    VAlmacenajeFinal = DameAlmacenajeSalidaCartera(VSCFechaInicial, VSCFechaFinal)
    '----- Obtengo Ventas de Aparatos de Período
    VVentasFinal = DameVentasElectronicosSalidaCartera(VSCFechaInicial, VSCFechaFinal)
    '----- Obtengo Compras de Oro y Plata de Período
    VComprasFinal = DameComprasSalidaCartera(VSCFechaInicial, VSCFechaFinal)
    '----- Obtengo Abonitos NO Aplicados totales
    VAbonitosFinal = DameAbonitosNOAplicados()
    '----- Inserto Resultados en el Buffer de Impresión
    Sql = "INSERT INTO ReporteCarteraBUFFER(SaldoInicialCapital, SaldoInicialInteres, PrestamosCapital, PrestamosInteres, PagosCapital, PagosInteres, EnajenacionCapitalRecuperado, EnajenacionInteresRecuperado, EnajenacionCapitalPorCobrar, EnajenacionInteresPorCobrar, VigenteCapital, VigenteInteres, VencidoCapital, VencidoInteres, Ajuste, CancelacionCapitalPlanPago, CancelacionComisionPlanPago, CancelacionComision, CancelacionPPExpress, CancelacionAbonoCapital, CancelacionCapitalCambiateTradicional, CancelacionComisionCambiateTradicional, PagosCapitalLiquidacionEnajenacion, PagosComisionLiquidacionEnajenacion, CancelacionComisionLiquidacionEnajenacion, ComisionPagada, PosibleCapitalEnajenar, PosibleComisionEnajenar, PosiblesBoletasEnajenar, " & _
          "PNCapitalTradicional, PNInteresTradicional, REInteresTradicional, LICapitalTradicional, LIInteresTradicional, ENCapitalTradicional, ENInteresTradicional, PCCapitalTradicional, PCInteresTradicional, VECapitalTradicional, VEInteresTradicional, ACCapitalTradicional, ACInteresTradicional, CFCapitalTradicional, CFInteresTradicional, PosibleEnajenacionCapitalTR, PosibleEnajenacionInteresTR, PosibleEnajenacionBoletasTR, IVA, LECapitalTradicional, LEComisionPropTradicional, LEComisionRestTradicional, Cero, ComisionPagadaTradicional, CompraOroPNCapital, CompraOroPNComision, CompraOroENCapital, CompraOroENComision, SaldoCaja, GastosPendientes, GastosCarteraInicial, VencidosCapitalPF25, VencidosComisionPF25, VencidosCapitalTR25, VencidosComisionTR25, " & _
          "CapitalTrabajo, EntradaPrestamo, RCRecargos, RCAlmacenaje, RCVentasAparatos, RCComprasMenores100, RCAbonitos, PenalizacionLA) " & _
          "VALUES(" & VCantidades(1) & ", " & VCantidades(2) & ", " & VCantidades(3) & ", " & VCantidades(4) & ", " & VCantidades(5) & ", " & VCantidades(6) & ", " & VCantidades(7) & ", " & VCantidades(8) & ", " & VCantidades(9) & ", " & VCantidades(10) & ", " & VCantidades(11) & ", " & VCantidades(12) & ", " & VCantidades(13) & ", " & VCantidades(14) & ", " & VAjusteFinal & ", " & VCantidades(27) & ", " & VCantidades(28) & ", " & VCantidades(29) & ", " & VCantidades(31) - VComisionPP & ", " & VCantidades(36) & ", " & VCantidades(38) & ", " & VCantidades(39) & ", " & VCantidades(44) & ", " & VCantidades(45) & ", " & VCantidades(46) & ", " & VCantidades(55) & ", " & VPrestamo - VCapitalCobrado & ", " & VInteres - VInteresCobrado & ", " & VBoletas & ", " & _
          VCantidades(56) & ", " & VCantidades(57) & ", " & VCantidades(58) & ", " & VCantidades(59) & ", " & VCantidades(60) & ", " & VCantidades(61) & ", " & VCantidades(62) & ", " & VCantidades(63) & ", " & VCantidades(64) & ", " & VCantidades(65) & ", " & VCantidades(66) & ", " & VCantidades(67) & ", " & VCantidades(68) & ", " & VCantidades(69) & ", " & VCantidades(70) & ", " & VPrestamoTradicional & ", " & VInteresTradicional & ", " & VBoletasTradicional & ", " & IvaGLOBAL & ", " & VCantidades(71) & ", " & VCantidades(72) & ", " & VCantidades(73) & ", 0, " & VCantidades(75) & ", " & VCantidades(85) & ", " & VCantidades(86) & ", " & VCantidades(87) & ", " & VCantidades(88) & ", " & VSaldoCaja & ", " & VGastosPendientes & ", " & VGastosCartera & ", " & _
          VVencidosCapitalPF25 & ", " & VVencidosComisionPF25 & ", " & VVencidosCapitalTR25 & ", " & VVencidosComisionTR25 & ", " & CapitalTrabajoGLOBAL & ", " & VEntradaPrestamo & ", " & VRecargosFinal & ", " & VAlmacenajeFinal & ", " & VVentasFinal & ", " & VComprasFinal & ", " & VAbonitosFinal & ", " & VCantidades(89) & ")"
    SBUFFER.Execute (Sql)
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCarteraBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).Enabled = True
       CatFechas(0).Enabled = True
       Campo(0).Enabled = True
       SwSALIR = 0
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
ContinuaReporte:
    '----- Reporte de Cartera
    SCRParametro = "": SCROrden = 0
    VCRParametros = 11
    VCRReporte = "Sicae0208020103.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "CARTERA"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaCartera": CRParametros(8) = "FECHA DE CARTERA: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "FechaSaldo": CRParametros(9) = IIf(VFechaSaldoInicial = "N", " ", Format(Format(Mid(VFechaSaldoInicial, 7, 2) + "/" + Mid(VFechaSaldoInicial, 5, 2) + "/" + Mid(VFechaSaldoInicial, 1, 4), "dd-mmm-yyyy"), ">"))
    TCRParametros(10) = "FechaComision": CRParametros(10) = "Comisión Pagada del día 1 al " + Format(Fecha(0).Text, "dd-mmm-yyyy") + " de Pagos:"
    TCRParametros(11) = "FechaComisionTradicional": CRParametros(11) = "Comisión Pagada del día 1 al " + Format(Fecha(0).Text, "dd-mmm-yyyy") + " de Tradicional:"
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: CARTERA"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    CatFechas(0).Enabled = True
    Campo(0).Enabled = True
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
       VSCInicio = IIf(IsNull(D0!SCInicio), "DOM", D0!SCInicio)
       VSCFinal = IIf(IsNull(D0!SCFinal), "SAB", D0!SCFinal)
    Else
       VDiasEnajenar = 0: VSCInicio = "DOM": VSCFinal = "SAB"
    End If
End Sub

