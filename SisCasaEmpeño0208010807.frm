VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form MBUtileriasProcesosCierreDiario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Cierre Diario"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12585
   Icon            =   "SisCasaEmpeño0208010807.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   12585
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1275
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   12495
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
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   12075
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   12135
      End
      Begin VB.Label LFecha 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1620
         TabIndex        =   3
         Top             =   300
         Width           =   10695
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Proceso:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   2055
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   12585
      _ExtentX        =   22199
      _ExtentY        =   1535
      ButtonWidth     =   3175
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar         "
            Object.ToolTipText     =   "Proceso de Cierre Diario"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   2760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":4904
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010807.frx":5630
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasProcesosCierreDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosCierreDiario
'   ARCHIVO     : SisCasaEmpeño0208010807.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: CIERRE DIARIO
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 21-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasVencidos As Integer
Dim VFechaVencimiento As String
Dim VFechaPlazo As String
Dim VDescripcion As String
Dim VCliente As String
Dim VPlazo As String
Dim VValores(25) As Double
Dim DValores(25) As String
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
Dim VNumeroPlazos As Integer
Dim VPeriodo As String
Dim VNoCliente As Long
Dim VFechaUltimoPago As String
Dim VConsecutivo As Long
Dim VFechaCierre As String
Dim VTipoSistema As Integer
Dim VPagosBoleta As Integer
Dim VPagosTotales As Integer
Dim VFechaAUP As Date
Dim VClienteHistorial As String
Dim VFolioAdjudicacion As Long
Dim VFechaCartera As String
Dim VFechaDolares As String
Dim VFechaMonedaNacional As String
Dim VVSaldoFinalCapitalPrestamos(7) As Double
Dim VVSaldoFinalInteresPrestamos(7) As Double
Dim VVSaldoFinalCapitalPagos(7) As Double
Dim VVSaldoFinalInteresPagos(7) As Double
Dim VVAjusteFinal(7) As Double
Dim VComisionPP As Double
Dim VCantidades(90) As Double
Dim VFechaBuscar As String
Dim VAjusteFinal As Double
Dim VCapital As Double
Dim VInteres As Double
Dim VImporte As Double
Dim VAjuste As Double
Dim VSaldoFinal As Double
Dim VSaldoInicial As Double
Dim ICategoria As Integer
Dim IDias As Integer
Dim VFechaInicioCierre As String
Dim VDiasAdicionales As Long
Dim VHoraSERV As String
Dim VDiasCierre As Long
Dim IDiasCierre As Long
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    If PrimerCierre() = "SI" Then
       VFechaCierre = FechaSISTEMA
       '----- Guardo Fechas de Corte del Control de Saldos POR PRIMERA VEZ
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(VFechaCierre, "yyyymmdd") & "', 0, 0)"
       Else
          Sql = "UPDATE SICAESaldosControl SET FechaCorteCartera = '" & Format(VFechaCierre, "yyyymmdd") & "', " & _
                                              "FechaCorteDolares = '" & Format(VFechaCierre, "yyyymmdd") & "', " & _
                                              "FechaCorteMonedaNacional = '" & Format(VFechaCierre, "yyyymmdd") & "', " & _
                                              "FechaInicioMonedaNacional = '" & Format(VFechaCierre, "yyyymmdd") & "', " & _
                                              "SaldoInicialMonedaNacional = 0, " & _
                                              "SaldoInicialDolares = 0 " & _
                                              "WHERE NoSucursal = " & NoSucursalGLOBAL
       End If
       SCONEXION.Execute (Sql)
    Else
       VFechaCierre = Format(CDate(DameFechaUltimoCierre(NoSucursalGLOBAL)) + 1, "dd/mm/yyyy")
    End If
    LFecha.Caption = Format(VFechaCierre, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si ya se hizo el CIERRE DEL DIA
                If ValidaCierre(Format(VFechaCierre, "yyyymmdd")) = "SI" Then
                   Mensaje "Esta fecha ya está CERRADA"
                   Unload Me
                   Exit Sub
                End If
                '----- Valido si es antes del Cierre de la Sucursal
                If VFechaCierre = FechaSISTEMA Then
                   VHoraSERV = Format(DeterminaHoraServidor(), "hhmm")
                   If Val(VHoraSERV) <= 1900 Then
                      If Siono("A D V E R T E N C I A" & Salto & Salto & "El Sistema Detecta que la Hora del Cierre DIARIO: " & Format(DeterminaHoraServidor(), "hh:mm AMPM") & Salto & "es MENOR a la hora del CIERRE de la SUCURSAL" & Salto & Salto & "UNA VEZ HECHO EL CIERRE DIARIO EL SISTEMA YA NO ACEPTARA NINGUN MOVIMIENTO" & Salto & Salto & "Desea Continuar con este Proceso?") = False Then
                         Unload Me
                         Exit Sub
                      End If
                   End If
                End If
                '----- Valido Fecha Adelante del Cierre Diario
                If CDate(VFechaCierre) > CDate(FechaSISTEMA) Then
                   Mensaje "La Fecha del CIERRE DIARIO no puede ser MAYOR a la Fecha del Sistema, Proceso NO Procede"
                   Unload Me
                   Exit Sub
                End If
                '----- Cierre Diario
                If Siono("Desea Continuar con el Proceso de Cierre Diario ?") = True Then
                   Toolbar1.Buttons(1).Enabled = False
                   Toolbar1.Buttons(2).Enabled = False
                   Mnu_Principal.Enabled = False
                   DoEvents
                   Screen.MousePointer = 11
                   '----- Calculo Días de Cierre
                   VDiasCierre = CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) - CDate(VFechaCierre)
                   If VDiasCierre <> 0 Then VDiasCierre = VDiasCierre - 1
                   Avance.Cls
                   For IDiasCierre = 0 To VDiasCierre
                       '----- Barra de Avance
                       If VDiasCierre <> 0 Then
                          UpdateStatus NARANJA, "C I E R R E   D I A R I O     " & Format(VFechaCierre, "dd-mmm-yyyy") & "     " & Format(IIf(IDiasCierre = 0, 1, IDiasCierre), "##,##0") & " / " & Format(VDiasCierre, "##,##0") & "        ", Avance, IDiasCierre / VDiasCierre, True
                       Else
                          UpdateStatus NARANJA, "C I E R R E   D I A R I O     " & Format(VFechaCierre, "dd-mmm-yyyy") & "     " & Format(1, "##,##0") & " / " & Format(1, "##,##0") & "        ", Avance, 1 / 1, True
                       End If
                       '********************************************
                       '*                                          *
                       '*     PROCESO DE CORRIMIENTO DE SALDOS     *
                       '*                                          *
                       '*               C A R T E R A              *
                       '*                                          *
                       '********************************************
                       '----- Determino Fecha Inicial de Cartera
                       VFechaCartera = DameFechaSaldosCartera(NoSucursalGLOBAL)
                       If VFechaCartera = "N" Then
                          VFechaCartera = DameFechaInicialSucursalCartera(NoSucursalGLOBAL)
                          If VFechaCartera = "N" Then
                             VFechaCartera = VFechaCierre
                          End If
                       End If
                       '----- Calculo Días de Funcionamiento de la Sucursal
                       Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaCartera)
                       '----- Inicializar Acumuladores por Categoría
                       For I = 1 To 7
                           VVAjusteFinal(I) = 0
                           VVSaldoFinalCapitalPrestamos(I) = 0
                           VVSaldoFinalInteresPrestamos(I) = 0
                           VVSaldoFinalCapitalPagos(I) = 0
                           VVSaldoFinalInteresPagos(I) = 0
                       Next I
                       '----- Recorro todos los Días necesarios
                       For IDias = 0 To Registros
                           '----- Obtengo Cartera X Categoría
                           For ICategoria = 1 To 7
                               '----- Inicializo Cantidades
                               For I = 1 To 90: VCantidades(I) = 0: Next I
                               VComisionPP = 0
                               '----- Determio Fecha
                               If IDias = 0 Then
                                  VFechaBuscar = Format(VFechaCartera, "yyyymmdd")
                                  VSaldoCapitalPrestamos = 0: VSaldoCapitalPagos = 0: VSaldoInteresPrestamos = 0: VSaldoInteresPagos = 0
                                  DameSaldosCartera NoSucursalGLOBAL, Format(CDate(VFechaCartera) - 1, "yyyymmdd"), ICategoria
                                  VCantidades(1) = VSaldoCapitalPrestamos
                                  VCantidades(2) = VSaldoInteresPrestamos
                                  VCantidades(75) = VSaldoCapitalPagos
                                  VCantidades(76) = VSaldoInteresPagos
                               Else
                                  VFechaBuscar = Format(CDate(VFechaCartera) + IDias, "yyyymmdd")
                                  VCantidades(1) = VVSaldoFinalCapitalPrestamos(ICategoria)
                                  VCantidades(2) = VVSaldoFinalInteresPrestamos(ICategoria)
                                  VCantidades(75) = VVSaldoFinalCapitalPagos(ICategoria)
                                  VCantidades(76) = VVSaldoFinalInteresPagos(ICategoria)
                               End If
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
                               '----- Obtengo Comisión Proporcional por ReEstrucutra de Préstamo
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
                                  '----- Recorro todos los registros seleccionados
                                  While Not D1.EOF
                                        '----- Agrego Comisión de ReEstrucutra de Préstamo
                                        VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                                        VComisionPP = VComisionPP + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                                        '----- Siguiente Registro
                                        D1.MoveNext
                                  Wend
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
                                  '----- Recorro todos los registros seleccionados
                                  While Not D1.EOF
                                        '----- Agrego Comisión por Cambio de Plan de Pago
                                        VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaValorProporcional), 0, Val(Format(D1!SumaValorProporcional, "000000000000.00")))
                                        '----- Siguiente Registro
                                        D1.MoveNext
                                  Wend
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
                                  '----- Recorro todos los registros seleccionados
                                  While Not D1.EOF
                                        '----- Agrego Comisión por Cambiate a Tradicional
                                        VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaComisionProporcional), 0, Val(Format(D1!SumaComisionProporcional, "000000000000.00")))
                                        '----- Siguiente Registro
                                        D1.MoveNext
                                  Wend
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
                                  VCantidades(89) = VCantidades(89) + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                               End If
                               '----- Obtengo Cancelación de Comisión por ReEstrucutra de Préstamo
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
                                              "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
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
                                                                      "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                      "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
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
                                                                      "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                      "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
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
                               '----- Obtengo Cancelación de Comisión por Cambiate a Tradicional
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
                                     "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                                                        "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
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
                                           "FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                                           "NoCategoria = " & ICategoria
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
                                           "FechaBoleta = '" & VFechaBuscar & "' AND " & _
                                           "NoCategoria = " & ICategoria
                               D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                               If Datavacio(D1, "") = False Then
                                  VCantidades(56) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
                                  VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                               End If
                               '----- Obtengo Liquidaciones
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
                               
                               
                                   Dim ds As New ADODB.Recordset, abonosACapital As Double, interesDeAbonoACapital As Double
                                   
Sql = "SELECT Sum(m.TotalPagado + (case when (b.periodo - abs(datediff(d, t.fechavencimiento, m.fechamovimiento))) between 0 and 15 then t.interes/2.0 when (b.periodo - abs(datediff(d, t.fechavencimiento, m.fechamovimiento))) between 16 and 21 then t.interes/4.0 else 0 end) - (m.RecargosNormal + m.InteresTotal)) AS SumaPrestamo, Sum(m.InteresTotal) AS SumaInteresTotal FROM SICAEMovimientosCaja AS m " & _
        "JOIN SICAEBoletasTradicional AS t ON t.Folio = m.Folio AND t.Refrendo = m.NoPago AND t.Estatus = 'AC' AND m.NoSucursal = t.NoSucursal " & _
        "JOIN SICAEBoletas AS b ON b.Folio = t.Folio AND b.NoSucursal = t.NoSucursal AND b.NoCategoria = " & CStr(ICategoria) & " " & _
      "WHERE m.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
            "t.Estatus = 'AC' AND m.TipoMovimiento = 3 AND " & _
            "m.Estatus = 'A' AND " & _
            "m.FechaMovimiento = '" & VFechaBuscar & "'"
    Call ds.Open(Sql, SCONEXION, adOpenKeyset, adLockOptimistic)
    If Datavacio(ds, "") = False Then
       abonosACapital = IIf(IsNull(ds!SumaPrestamo), 0, Val(Format(ds!SumaPrestamo, "000000000000.00")))
       interesDeAbonoACapital = IIf(IsNull(ds!SumaInteresTotal), 0, Val(Format(ds!SumaInteresTotal, "000000000000.00")))
    End If
    Call ds.Close
    Set ds = Nothing
    
                               
                               '***********************************************
                               '*                                             *
                               '*     C A L C U L O    D E    S A L D O S     *
                               '*                                             *
                               '***********************************************
                               '----- Calculo Ajuste Final
                               VVAjusteFinal(ICategoria) = VCantidades(32) - (VCantidades(33) + VCantidades(34))
                               '----- Calculo Cartera

                               VVSaldoFinalCapitalPrestamos(ICategoria) = VCantidades(1) + VCantidades(3) + VCantidades(56)
VVSaldoFinalCapitalPagos(ICategoria) = abonosACapital + VCantidades(75) + VCantidades(5) + VCantidades(9) + VCantidades(27) + VCantidades(42) + VCantidades(44) + VCantidades(59) + VCantidades(61) + VCantidades(71)
                               VVSaldoFinalInteresPrestamos(ICategoria) = VCantidades(2) + VCantidades(4) + VCantidades(57)
VVSaldoFinalInteresPagos(ICategoria) = interesDeAbonoACapital + VCantidades(76) - VCantidades(89) + (VCantidades(6) + VVAjusteFinal(ICategoria)) + VCantidades(10) + (VCantidades(31) - VComisionPP) + VCantidades(35) + VCantidades(28) + VCantidades(29) + VCantidades(43) + VCantidades(45) + VCantidades(46) + VCantidades(60) + VCantidades(62) + VCantidades(72) + VCantidades(73)
                               '----- Guardo Saldos del Día
                               Set D1 = New ADODB.Recordset
                               Sql = "SELECT * FROM SICAESaldosCartera WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Fecha = '" & VFechaBuscar & "' AND " & _
                                                                            "NoCategoria = " & ICategoria
                               D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                               If Datavacio(D1, "") = True Then
                                  '------ Inserto Saldo Final de Cartera por PRIMERA VEZ
                                  Sql = "INSERT INTO SICAESaldosCartera(NoSucursal, Fecha, NoCategoria, CapitalPrestamos, InteresPrestamos, CapitalPagos, InteresPagos) " & _
                                        "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & ICategoria & ", " & VVSaldoFinalCapitalPrestamos(ICategoria) & ", " & VVSaldoFinalInteresPrestamos(ICategoria) & ", " & VVSaldoFinalCapitalPagos(ICategoria) & ", " & VVSaldoFinalInteresPagos(ICategoria) & ")"
                               Else
                                  '----- Solo se Actualizan Saldos
                                  Sql = "UPDATE SICAESaldosCartera SET CapitalPrestamos = " & VVSaldoFinalCapitalPrestamos(ICategoria) & ", " & _
                                                                      "InteresPrestamos = " & VVSaldoFinalInteresPrestamos(ICategoria) & ", " & _
                                                                      "CapitalPagos = " & VVSaldoFinalCapitalPagos(ICategoria) & ", " & _
                                                                      "InteresPagos = " & VVSaldoFinalInteresPagos(ICategoria) & " " & _
                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Fecha = '" & VFechaBuscar & "' AND " & _
                                              "NoCategoria = " & ICategoria
                               End If
                               SCONEXION.Execute (Sql)
                           Next ICategoria
                       Next IDias
                       '----- Guardo Fechas de Corte del Control de Saldos de Cartera
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          '----- Inserto por Primera Vez
                          Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFechaCierre, "yyyymmdd") & "', ' ', ' ', ' ', 0, 0)"
                       Else
                          '----- Se actualiza Registro
                          Sql = "UPDATE SICAESaldosControl SET FechaCorteCartera = '" & Format(VFechaCierre, "yyyymmdd") & "' " & _
                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL
                       End If
                       SCONEXION.Execute (Sql)
                       '********************************************
                       '*                                          *
                       '*     PROCESO DE CORRIMIENTO DE SALDOS     *
                       '*                                          *
                       '*               D O L A R E S              *
                       '*                                          *
                       '********************************************
                       '----- Determino Fecha Inicial de Cartera
                       VFechaDolares = DameFechaSaldosDolares(NoSucursalGLOBAL)
                       If VFechaDolares = "N" Then
                          VFechaDolares = DameFechaInicialSucursalDolares(NoSucursalGLOBAL)
                          If VFechaDolares = "N" Then
                             VFechaDolares = VFechaCierre
                          End If
                       End If
                       '----- Determino Saldo Inicial
                       VSaldoInicial = DameSaldosDolares(NoSucursalGLOBAL, Format(CDate(VFechaDolares) - 1, "yyyymmdd"))
                       '----- Calculo Días de Funcionamiento de la Sucursal
                       Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaDolares)
                       VSaldoFinal = 0
                       '----- Recorro todos los Días necesarios
                       For IDias = 0 To Registros
                           '----- Inicializo Cantidades
                           For I = 1 To 10: VCantidades(I) = 0: Next I
                           '----- Determio Fecha
                           If IDias = 0 Then
                              VFechaBuscar = Format(VFechaDolares, "yyyymmdd")
                              VCantidades(1) = VSaldoInicial
                           Else
                              VFechaBuscar = Format(CDate(VFechaDolares) + IDias, "yyyymmdd")
                              VCantidades(1) = VSaldoFinal
                           End If
                           '----- Obtengo Venta de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares FROM SICAEDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento = 2 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(2) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
                           End If
                           '----- Obtengo Aportaciones de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "CajaCorporativo = 1 AND " & _
                                       "FechaAportacion = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(3) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
                           End If
                           '----- Obtengo Compra de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares FROM SICAEDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento = 1 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(4) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
                           End If
                           '----- Obtengo Retiro de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "CajaCorporativo = 1 AND " & _
                                       "FechaRetiro = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(5) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
                           End If
                           '----- Calculo Saldo Final
                           VSaldoFinal = VCantidades(1) + VCantidades(3) - VCantidades(5) + VCantidades(4) - VCantidades(2)
                           '----- Guardo Saldos del Día
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = True Then
                              '------ Inserto Saldo Final de Dólares por PRIMERA VEZ
                              Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                    "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(1) & ", " & VSaldoFinal & ")"
                           Else
                              '------ Solo Actualizo Saldos
                              Sql = "UPDATE SICAESaldosDolares SET SaldoInicial = " & VCantidades(1) & ", SaldoFinal = " & VSaldoFinal & " " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "Fecha = '" & VFechaBuscar & "'"
                           End If
                           SCONEXION.Execute (Sql)
                       Next IDias
                       '----- Valido Saldos en Cero
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFechaCierre, "yyyymmdd") & "', 0, 0)"
                          SCONEXION.Execute (Sql)
                       End If
                       '----- Guardo Fechas de Corte del Control de Saldos de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", ' ', '" & Format(VFechaCierre, "yyyymmdd") & "', ' ', ' ', 0, 0)"
                       Else
                          Sql = "UPDATE SICAESaldosControl SET FechaCorteDolares = '" & Format(VFechaCierre, "yyyymmdd") & "' " & _
                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL
                       End If
                       SCONEXION.Execute (Sql)
                       '********************************************
                       '*                                          *
                       '*     PROCESO DE CORRIMIENTO DE SALDOS     *
                       '*                                          *
                       '*      M O N E D A    N A C I O N A L      *
                       '*                                          *
                       '********************************************
                       '----- Determino Fecha Inicial de Moneda Nacional
                       VFechaMonedaNacional = DameFechaSaldosMonedaNacional(NoSucursalGLOBAL)
                       If VFechaMonedaNacional = "N" Then
                          VFechaMonedaNacional = DameFechaInicialSucursalMonedaNacional(NoSucursalGLOBAL)
                          If VFechaMonedaNacional = "N" Then
                             VFechaMonedaNacional = VFechaCierre
                          End If
                       End If
                       '----- Determino Saldo Inicial
                       VSaldoInicial = DameSaldosMonedaNacional(NoSucursalGLOBAL, Format(CDate(VFechaMonedaNacional) - 1, "yyyymmdd"))
                       '----- Calculo Días de Funcionamiento de la Sucursal
                       Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaMonedaNacional)
                       VSaldoFinal = 0
                       '----- Recorro todos los Días necesarios
                       For IDias = 0 To Registros
                           '----- Inicializo Cantidades
                           For I = 1 To 90: VCantidades(I) = 0: Next I
                           '----- Determio Fecha
                           If IDias = 0 Then
                              VFechaBuscar = Format(VFechaMonedaNacional, "yyyymmdd")
                              VCantidades(40) = VSaldoInicial
                           Else
                              VFechaBuscar = Format(CDate(VFechaMonedaNacional) + IDias, "yyyymmdd")
                              VCantidades(40) = VSaldoFinal
                           End If
                           '*********************
                           '*                   *
                           '*     P A G O S     *
                           '*                   *
                           '*********************
                           '----- Obtengo Pagos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                 "FROM SICAEMovimientosCaja " & _
                                 "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                            "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                 "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                       "SICAEBoletas.Estatus <> 'FC' AND " & _
                                       "SICAEMovimientosCaja.TipoMovimiento = 2"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(1) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                           End If
                           '----- Obtengo Pagos en Combinación con Cambiate a Tradicional (Sumada a Pagos)
                           Set D1 = New ADODB.Recordset
                           If PlataformaDATOS = "ACCESS" Then
                              Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                    "FROM (SICAEMovimientosCaja " & _
                                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                  "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                          "SICAEBoletas.Estatus = 'FC' AND " & _
                                          "SICAEPagosFijos.Estatus = 'PT'"
                           Else
                              Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                    "FROM SICAEMovimientosCaja " & _
                                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                  "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                          "SICAEBoletas.Estatus = 'FC' AND " & _
                                          "SICAEPagosFijos.Estatus = 'PT'"
                           End If
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                           End If
                           '----- Obtengo Almacenaje Cobrado en Liquidación TOTAL como PENALIZACION
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "TipoPago = 25"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                           End If
                           '----- Obtengo Recargos de Pagos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "TipoPago = 1"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(2) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                           End If
                           '----- Obtengo Comisión por ReEstrucutra de Préstamo
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "Estatus = 'A' AND " & _
                                       "TipoPago = 2"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(20) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                           End If
                           '----- Obtengo Capital y Comisión por Cambio de Plan de Pago
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ValorProporcional) AS SValorProporcional, Sum(Prestamo) AS SPrestamo FROM SICAEBoletasCanceladasVirtual " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                                       "Estatus = 'A'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(16) = IIf(IsNull(D1!SValorProporcional), 0, D1!SValorProporcional)
                              VCantidades(17) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                           End If
                           '----- Obtengo Comisión por Cambiate a Plan Tradicional
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ComisionProporcional) AS SComisionProporcional, Sum(CapitalCancelar) AS SCapitalCancelar FROM SICAEBoletasCambiateTradicional " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaCambiate = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(18) = IIf(IsNull(D1!SComisionProporcional), 0, D1!SComisionProporcional)
                              VCantidades(19) = IIf(IsNull(D1!SCapitalCancelar), 0, D1!SCapitalCancelar)
                           End If
                           '----- Obtengo Notas de Extravío
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "TipoPago IN (3,15)"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(11) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                           End If
                           '----- Obtengo Préstamos Nuevos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoPrestamo = 'PF' AND " & _
                                       "Estatus <> 'CA' AND " & _
                                       "Estatus <> 'CI' AND " & _
                                       "Estatus <> 'CN' AND " & _
                                       "FechaBoleta = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(12) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                           End If
                           '*********************************
                           '*                               *
                           '*     T R A D I C I O N A L     *
                           '*                               *
                           '*********************************
                           '----- Obtengo Refrendos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS STotal FROM SICAEMovimientosCaja " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento = 3 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(4) = IIf(IsNull(D1!STotal), 0, D1!STotal)
                           End If
                           '----- Obtengo Recargos de Refrendos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoPago = 11 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(5) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
                           End If
                           '----- Obtengo Liquidaciones
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Prestamo) AS SPrestamo, Sum(InteresTotal) AS SInteresTotal FROM SICAEMovimientosCaja " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento IN (4,5,6) AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(6) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                              VCantidades(7) = IIf(IsNull(D1!SInteresTotal), 0, D1!SInteresTotal)
                           End If
                           '----- Obtengo Recargos de Liquidaciones
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoPago IN (12,13,14) AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(8) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
                           End If
                           '----- Obtengo Notas de Crédito Tradicional
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "TipoPrestamo = 'TR' AND " & _
                                       "FechaNota = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(23) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
                           End If
                           '----- Obtengo Notas de Crédito Fijos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "TipoPrestamo = 'PF' AND " & _
                                       "FechaNota = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(32) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
                           End If
                           '----- Obtengo Préstamos Nuevos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoPrestamo = 'TR' AND " & _
                                       "Estatus <> 'CA' AND " & _
                                       "Estatus <> 'CI' AND " & _
                                       "Estatus <> 'CN' AND " & _
                                       "FechaBoleta = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(13) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                           End If
                           '*************************
                           '*                       *
                           '*     J O Y E R I A     *
                           '*                       *
                           '*************************
                           '----- Obtengo Ventas de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasJoyeriaGeneral " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoVenta = 'T' AND " & _
                                       "Estatus IN ('A','E') AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(26) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
                           End If
                           '----- Obtengo Separado y Pagos de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
                                 "FROM SICAEVentasJoyeriaGeneral " & _
                                 "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                                       "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                                 "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                                       "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(27) = VCantidades(27) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '----- Obtengo Liquidaciones de Separado de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
                                 "FROM SICAEVentasJoyeriaGeneral " & _
                                 "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                                       "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                                 "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                                       "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(28) = VCantidades(28) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '********************************
                           '*                              *
                           '*     DEPOSITO DE VOUCHERS     *
                           '*                              *
                           '********************************
                           '----- Obtengo Ventas de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasJoyeriaGeneral " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoVenta = 'T' AND " & _
                                       "Estatus IN ('A','E') AND " & _
                                       "Modo IN ('V','D','M') AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
                           End If
                           '----- Obtengo Separado y Pagos de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
                                 "FROM SICAEVentasJoyeriaGeneral " & _
                                 "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                                       "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                                 "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                                       "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                                       "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '----- Obtengo Liquidaciones de Separado de Joyería
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
                                 "FROM SICAEVentasJoyeriaGeneral " & _
                                 "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                                       "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                                 "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                                       "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                                       "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '***********************************
                           '*                                 *
                           '*     E L E C T R O N I C O S     *
                           '*                                 *
                           '***********************************
                           '----- Obtengo Ventas de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasElectronicosGeneral " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoVenta = 'T' AND " & _
                                       "Estatus IN ('A','E') AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(71) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
                           End If
                           '----- Obtengo Separado y Pagos de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota " & _
                                 "FROM SICAEVentasElectronicosGeneral " & _
                                 "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                                            "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                                 "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                                       "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(72) = VCantidades(72) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '----- Obtengo Liquidaciones de Separado de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota " & _
                                 "FROM SICAEVentasElectronicosGeneral " & _
                                 "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                                            "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                                 "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                                       "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(73) = VCantidades(73) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '************************************************
                           '*                                              *
                           '*     DEPOSITO DE VOUCHERS DE ELECTRONICOS     *
                           '*                                              *
                           '************************************************
                           '----- Obtengo Ventas de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasElectronicosGeneral " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoVenta = 'T' AND " & _
                                       "Estatus IN ('A','E') AND " & _
                                       "Modo IN ('V','D','M') AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
                           End If
                           '----- Obtengo Separado y Pagos de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota " & _
                                 "FROM SICAEVentasElectronicosGeneral " & _
                                 "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                                            "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                                 "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                                       "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                                       "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '----- Obtengo Liquidaciones de Separado de Electrónicos
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota " & _
                                 "FROM SICAEVentasElectronicosGeneral " & _
                                 "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                                            "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                                 "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                       "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                                       "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                                       "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              D1.MoveFirst
                              While Not D1.EOF
                                    '----- Acumulo Importe
                                    VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                    '----- Siguiente Registro
                                    D1.MoveNext
                              Wend
                           End If
                           '*************************************
                           '*                                   *
                           '*     COMPRA - VENTA DE DOLARES     *
                           '*                                   *
                           '*************************************
                           '----- Obtengo Venta de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(CantidadPesos) AS SVentaDolares FROM SICAEDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento = 2 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(9) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
                           End If
                           '----- Obtengo Compra de Dólares
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(CantidadPesos) AS SCompraDolares FROM SICAEDolares " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "TipoMovimiento = 1 AND " & _
                                       "Estatus = 'A' AND " & _
                                       "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(14) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
                           End If
                           '*****************************************************
                           '*                                                   *
                           '*     APORTACIONES Y RETIROS DE MONEDA NACIONAL     *
                           '*                                                   *
                           '*****************************************************
                           '----- Obtengo Aportaciones Moneda Nacional
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesMonedaNacional " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "CajaCorporativo = 1 AND " & _
                                       "FechaAportacion = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(10) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
                           End If
                           '----- Obtengo Retiros Moneda Nacional
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosMonedaNacional " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "CajaCorporativo = 1 AND " & _
                                       "FechaRetiro = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(15) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
                           End If
                           '****************************
                           '*                          *
                           '*     GASTOS GENERALES     *
                           '*                          *
                           '****************************
                           '----- Gastos Generales
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SGastosGenerales FROM SICAEGastosGenerales " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "GastoPorComprobar = 0 AND " & _
                                       "FechaGasto = '" & VFechaBuscar & "' "
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(29) = IIf(IsNull(D1!SGastosGenerales), 0, D1!SGastosGenerales)
                           End If
                           '----- Entradas a Caja
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SEntradas FROM SICAEGastosEntradasCaja " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaEntrada = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(30) = IIf(IsNull(D1!SEntradas), 0, D1!SEntradas)
                           End If
                           '----- Salidas de Caja
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SSalidas FROM SICAEGastosSalidasCaja " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaSalida = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(33) = IIf(IsNull(D1!SSalidas), 0, D1!SSalidas)
                           End If
                           '***********************************
                           '*                                 *
                           '*     O R O    Y    P L A T A     *
                           '*                                 *
                           '***********************************
                           '----- Compra de Oro y Plata
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Total) AS STotal FROM SICAEOroPlataGeneral " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus IN ('V', 'S') AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(39) = IIf(IsNull(D1!STotal), 0, D1!STotal)
                           End If
                           '**************************************************
                           '*                                                *
                           '*     P A G O S    D E    S E R V I C I O S      *
                           '*                                                *
                           '**************************************************
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(Importe) AS SumaImporte, Sum(Comision) AS SumaComision FROM SICAEPagosServicios " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "FechaPago = '" & VFechaBuscar & "' AND " & _
                                       "Estatus = 'A'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(77) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                              VCantidades(78) = IIf(IsNull(D1!SumaComision), 0, D1!SumaComision)
                           End If
                           '----- Determino Valores de PAGOS DE SERVICIOS para Reporte
                           VCantidades(63) = VCantidades(77)
                           VCantidades(64) = VCantidades(78)
                           '***************************
                           '*                         *
                           '*     A B O N I T O S     *
                           '*                         *
                           '***************************
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Estatus = 'A' AND " & _
                                       "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                       "TipoPago IN (20)"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = False Then
                              VCantidades(79) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                           End If
                           '----- Calculo Saldo Final
                           VSaldoFinal = VCantidades(40) + VCantidades(1) + VCantidades(2) + VCantidades(3) + VCantidades(9) + VCantidades(26) + VCantidades(27) + VCantidades(28) + VCantidades(71) + VCantidades(72) + VCantidades(73) + _
                                         VCantidades(10) + VCantidades(11) + VCantidades(34) + VCantidades(20) + VCantidades(16) + VCantidades(18) + VCantidades(4) + VCantidades(5) + _
                                         VCantidades(6) + VCantidades(8) + VCantidades(24) + VCantidades(25) + VCantidades(30) + VCantidades(21) + VCantidades(22) + VCantidades(7) + VCantidades(63) + VCantidades(64) + VCantidades(79) - _
                                         VCantidades(23) - VCantidades(32) - (VCantidades(12) - VCantidades(17) - VCantidades(19)) - VCantidades(13) - VCantidades(14) - VCantidades(15) - _
                                         VCantidades(29) - VCantidades(33) - VCantidades(39) - VCantidades(41) - VCantidades(21) - VCantidades(22)
                           '----- Guardo Saldos del Día
                           Set D1 = New ADODB.Recordset
                           Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "Fecha = '" & VFechaBuscar & "'"
                           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D1, "") = True Then
                              '------ Inserto Saldo Final de Moneda Nacional por PRIMERA VEZ
                              Sql = "INSERT INTO SICAESaldosMonedaNacional(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                    "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(40) & ", " & VSaldoFinal & ")"
                           Else
                              '----- Solo Actualizo Saldos
                              Sql = "UPDATE SICAESaldosMonedaNacional SET SaldoInicial = " & VCantidades(40) & ", " & _
                                                                         "SaldoFinal = " & VSaldoFinal & " " & _
                                                                   "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                         "Fecha = '" & VFechaBuscar & "'"
                           End If
                           SCONEXION.Execute (Sql)
                       Next IDias
                       '----- Valido Saldos en Cero
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosMonedaNacional(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFechaCierre, "yyyymmdd") & "', 0, 0)"
                          SCONEXION.Execute (Sql)
                       End If
                       '----- Guardo Fechas de Corte del Control de Saldos de Moneda Nacional
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", ' ', ' ', '" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(VFechaCierre, "yyyymmdd") & "', 0, 0)"
                       Else
                          Sql = "UPDATE SICAESaldosControl SET FechaCorteMonedaNacional = '" & Format(VFechaCierre, "yyyymmdd") & "' " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL
                       End If
                       SCONEXION.Execute (Sql)
                       '*******************************************
                       '*                                         *
                       '*     PROCESO DE CIERRE DE INVENTARIO     *
                       '*                                         *
                       '*               B O L E T A S             *
                       '*                                         *
                       '*******************************************
                       CierreInventarioDiario
                       '********************************************************
                       '*                                                      *
                       '*     PROCESO DE GENERACION DE MOVIMIENTOS DIARIOS     *
                       '*                                                      *
                       '*                  A C U M U L A D O S                 *
                       '*                                                      *
                       '********************************************************
                       GeneracionMovimientosDiarios VFechaCierre
                       '****************************************
                       '*                                      *
                       '*     ACTUALIZACION DE DIA CERRADO     *
                       '*                                      *
                       '****************************************
                       If PrimerCierre() = "NO" Then
                          '----- UN DIA
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT * FROM SICAECierreDiario WHERE Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = True Then
                             Sql = "INSERT INTO SICAECierreDiario(Fecha, Hora, Cierre) " & _
                                   "VALUES('" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', 'S')"
                          Else
                             Sql = "UPDATE SICAECierreDiario SET Cierre = 'S' " & _
                                                          "WHERE Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                          End If
                          SCONEXION.Execute (Sql)
                       Else
                          '----- CIEN DIAS
                          VFechaInicioCierre = Format(CDate(VFechaCierre) - 100, "yyyymmdd")
                          For IDias = 0 To 100
                              Sql = "INSERT INTO SICAECierreDiario(Fecha, Hora, Cierre) " & _
                                    "VALUES('" & Format(CDate(Mid(VFechaInicioCierre, 7, 2) + "/" + Mid(VFechaInicioCierre, 5, 2) + "/" + Mid(VFechaInicioCierre, 1, 4)) + IDias, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', 'S')"
                              SCONEXION.Execute (Sql)
                          Next IDias
                          '----- MAS UN DIA
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT * FROM SICAECierreDiario WHERE Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = True Then
                             Sql = "INSERT INTO SICAECierreDiario(Fecha, Hora, Cierre) " & _
                                   "VALUES('" & Format(VFechaCierre, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', 'S')"
                          Else
                             Sql = "UPDATE SICAECierreDiario SET Cierre = 'S' " & _
                                                            "WHERE Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
                          End If
                          SCONEXION.Execute (Sql)
                       End If
                       '----- Incremento Fecha de Cierre
                       VFechaCierre = Format(CDate(VFechaCierre) + 1, "dd/mm/yyyy")
                   Next IDiasCierre
                   Avance.Cls
                   Screen.MousePointer = 0
                   '----- Despliego Proceso Terminado
                   Mensaje "El Proceso de CIERRE DIARIO terminó Exitosamente"
                   '----- Despliego Sucursal
                   MBMenuPrincipal.Caption = "    SICAE - Sistema de Casas de Empeño  - 4.02.21 -   Sucursal   " & NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL + " [" + Format(NoSucursalGLOBAL, "00") + "]     Fecha de Cierre: " & Format(DameFechaUltimoCierre(NoSucursalGLOBAL), "dd-mmm-yyyy")
                   Unload Me
                   Exit Sub
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cierre Diario
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
Private Sub CierreInventarioDiario()
    '----- Elimino Inventario ANTERIOR
    Sql = "DELETE FROM SICAESaldosInventarioBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Fecha = '" & Format(VFechaCierre, "yyyymmdd") & "'"
    SCONEXION.Execute (Sql)
    '----- Cierre de Inventario Diario de Boletas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'PE' " & _
                                           "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       While Not D1.EOF
             '----- Contador
             Contador = Contador + 1
             '----- Inicializo Valores
             VCapitalCobrado = 0: VInteresCobrado = 0
             '----- Calculo Valores de Pagos
             If D1!TipoPrestamo = "PF" Then
                '----- Obtengo Capital Cobrado
                InteresPASO = 0: ImportePASO = 0: AjustePASO = 0
                VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D1!folio)
                '----- Obtengo Interes Cobrado
                VInteresCobrado = InteresPASO
             End If
             '----- Inserto Datos de Inventario de Boletas
             Sql = "INSERT INTO SICAESaldosInventarioBoletas(NoSucursal, Fecha, Consecutivo, Hora, Folio, NoCategoria, TipoPrestamo, Capital, Almacenaje, Custodia, Administracion, InteresDividido, IvaInteres, PagosCapital, PagosInteres, Bonificaciones, Adjudicados) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFechaCierre, "yyyymmdd") & "', " & Contador & ", '" & DeterminaHoraServidor() & "', " & D1!folio & ", " & D1!NoCategoria & ", '" & D1!TipoPrestamo & "', " & D1!Prestamo & ", " & _
                   D1!Almacenaje & ", " & D1!Custodia & ", " & D1!Administracion & ", " & D1!InteresDividido & ", " & D1!IvaInteres & ", " & VCapitalCobrado & ", " & VInteresCobrado & ", 0, 0)"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneracionMovimientosDiarios(CFecha As String)
   Dim IDias As Integer
   Dim VFecha As String
   Dim VFechaProceso As String
   Dim RegistrosDias As Integer
   Dim VValores(400, 50) As Double
   Dim VCapitalRecuperado As Double
   Dim VInteresAlmacenaje As Double
   Dim VInteresAdministracion As Double
   Dim VInteresCustodia As Double
   Dim VInteresInteresDividido As Double
   Dim VInteresIvaInteres As Double
   Dim VAjusteFinal As Double
   Dim VAjuste As Double
   Dim LBonificacion As String
   Dim VBonificacion As Double
   Dim PBonificacion As Double
   Dim VAdjudicacionPAGADA As Double
   Dim VCapital As Double
   Dim VInteres As Double
   Dim VImporte As Double
   Dim VVencidosPF As Long
   Dim VUniversoPF As Long
   Dim VVencidosTR As Long
   Dim VUniversoTR As Long
   Dim VFechaVencido01 As String
   Dim VFechaVencido15 As String
   Dim VFechaVencido25 As String
   Dim VFechaInicioMes As String
   Dim VBInteresAlmacenaje As Double
   Dim VBInteresAdministracion As Double
   Dim VBInteresCustodia As Double
   Dim VBInteresInteresDividido As Double
   Dim VBInteresIvaInteres As Double
   '**********************************************************************************
   '*                                                                                *
   '*      G E N E R A C I O N    D E    M O V I M I E N T O S    D I A R I O S      *
   '*                                                                                *
   '**********************************************************************************
   IDias = 1
   '----- Inicializo Valores del Día
   For I = 1 To 50: VValores(IDias, I) = 0: Next I
   VAdjudicacionPAGADA = 0
   '----- Determino Fecha de Proceso y Vencimiento
   If Val(Format(CFecha, "dd")) = 1 Then
      VFechaInicioMes = Format("01/" + Format(CFecha, "mm") + "/" + Format(CFecha, "yyyy"), "yyyymmdd")
   Else
      VFechaInicioMes = Format(CDate(Format(CFecha, "dd/mm/yyyy")), "yyyymmdd")
   End If
   VFechaProceso = Format(CDate(Format(CFecha, "dd/mm/yyyy")), "yyyymmdd")
   VFechaVencido01 = Format(CDate(Format(CFecha, "dd/mm/yyyy")), "yyyymmdd")
   VFechaVencido15 = Format(CDate(Format(CFecha, "dd/mm/yyyy")) + 15, "yyyymmdd")
   VFechaVencido25 = Format(CDate(Format(CFecha, "dd/mm/yyyy")) + 25, "yyyymmdd")
   VFecha = Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)
   '*********************************************
   '*      F e c h a   d e   P r o c e s o      *
   '*********************************************
   VValores(IDias, 2) = Format(VFecha, "dd")
   VValores(IDias, 3) = Format(VFecha, "mm")
   VValores(IDias, 4) = Format(VFecha, "yyyy")
   '**********************************************************
   '*      C a r t e r a    F i n a l    d e l    D í a      *
   '**********************************************************
   VValores(IDias, 5) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaProceso, 0)
   '**********************************************************************
   '*      C A R T E R A    D E    S I S T E M A    A N T E R I O R      *
   '**********************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosGenerales " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "FechaGasto <= '" & VFechaProceso & "' AND " & _
               "NoConcepto = 35 AND " & _
               "Estatus = 'A' AND " & _
               "Pagado = 'NO'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 5) = VValores(IDias, 5) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '***********************************************
   '*      P r é s t a m o s   d e l   D í a      *
   '***********************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus <> 'CA' AND " & _
               "Estatus <> 'CI' AND " & _
               "Estatus <> 'CN' AND " & _
               "FechaBoleta = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 6) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 7) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '***************************************************
   '*      P a g o s   d e l   D í a   P A G O S      *
   '***************************************************
   Set D1 = New ADODB.Recordset
   If PlataformaDATOS = "ACCESS" Then
      Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                   "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                   "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                   "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                   "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo,  " & _
                   "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
                   "SICAEPagosFijos.PIvaInteres " & _
            "FROM (SICAEMovimientosCaja " & _
            "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                       "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
            "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                          "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
            "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "' AND " & _
                  "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
   Else
      Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                   "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                   "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                   "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                   "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo, " & _
                   "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
                   "SICAEPagosFijos.PIvaInteres " & _
            "FROM SICAEMovimientosCaja " & _
            "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                       "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
            "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                          "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
            "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "' AND " & _
                  "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
   End If
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      '----- Recorro todos los registros seleccionados
      While Not D1.EOF
            '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
            If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
            Else
               '----- Obtengo Capital e Interes Recuparado
               VCapitalRecuperado = 0: VInteresAlmacenaje = 0: VInteresAdministracion = 0: VInteresCustodia = 0: VInteresInteresDividido = 0: VInteresIvaInteres = 0
               If D1!EstatusPagoFijo = "PT" Then
                  VCapitalRecuperado = D1!capital
                  VInteresAlmacenaje = D1!PAlmacenaje
                  VInteresAdministracion = D1!PAdministracion
                  VInteresCustodia = D1!PCustodia
                  VInteresInteresDividido = D1!PInteresDividido
                  VInteresIvaInteres = D1!PIvaInteres
               Else
                  VCapitalRecuperado = D1!capital
                  If D1!EstatusBoleta = "FA" And D1!EstatusPagoFijo = "PC" Then
                     VInteresAlmacenaje = D1!PAlmacenaje
                  End If
               End If
               '----- Calculo Ajuste Final
               VAjusteFinal = D1!Importe - (VCapitalRecuperado + (VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres))
               '----- Ajuste Final
               VInteresAlmacenaje = VInteresAlmacenaje - VAjusteFinal
               '----- Cantidad de Pagos
               VValores(IDias, 8) = VValores(IDias, 8) + 1
               '----- Monto de Pago Total
               VValores(IDias, 9) = VValores(IDias, 9) + VCapitalRecuperado + VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
               '----- Capital Pagado
               VValores(IDias, 10) = VValores(IDias, 10) + VCapitalRecuperado
               '----- Almacenaje
               VValores(IDias, 11) = VValores(IDias, 11) + VInteresAlmacenaje
               '----- Interes
               VValores(IDias, 12) = VValores(IDias, 12) + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido
               '----- IVA Interes
               VValores(IDias, 13) = VValores(IDias, 13) + VInteresIvaInteres
            End If
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '***************************************************************
   '*      P a g o s   d e l   D í a   T R A D I C I O N A L      *
   '***************************************************************
   Set D1 = New ADODB.Recordset
   If PlataformaDATOS = "ACCESS" Then
      Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                   "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                   "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                   "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                   "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                   "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo " & _
            "FROM (SICAEMovimientosCaja " & _
            "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                  "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
            "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                       "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
            "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                  "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "'"
   Else
      Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                   "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                   "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                   "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                   "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                   "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo " & _
            "FROM SICAEMovimientosCaja " & _
            "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                  "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
            "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                       "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
            "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                  "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "'    "
   End If
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      '----- Recorro todos los registros seleccionados
      While Not D1.EOF
            '----- Determino Posible Bonificación
            LBonificacion = ""
            If D1!TipoMovimiento = 4 Then
               LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION"
            End If
            If D1!TipoMovimiento = 5 Then
               LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL"
            End If
            If D1!TipoMovimiento = 6 Then
               LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS"
            End If
            '----- Verifico si Hay Bonificación
            VBonificacion = DameBonificacionesTradicional(NoSucursalGLOBAL, D1!folio, VFechaProceso, "TR", LBonificacion)
            '----- Caclulo Total
            If VBonificacion = 0 Then
               '----- SIN BONIFICACION
               VInteresAlmacenaje = D1!Almacenaje
               VInteresAdministracion = D1!Administracion
               VInteresCustodia = D1!Custodia
               VInteresInteresDividido = D1!InteresDividido
               VInteresIvaInteres = D1!IvaInteres
            Else
               '----- CON BONIFICACION
               PBonificacion = Val(Format((VBonificacion / (D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres)), "000000000000000.00"))
               VBInteresAdministracion = Val(Format(D1!Administracion * PBonificacion, "000000000000000.00"))
               VBInteresCustodia = Val(Format(D1!Custodia * PBonificacion, "000000000000000.00"))
               VBInteresInteresDividido = Val(Format(D1!InteresDividido * PBonificacion, "000000000000000.00"))
               VBInteresIvaInteres = Val(Format(D1!IvaInteres * PBonificacion, "000000000000000.00"))
               '----- Ajusto CENTAVOS
               VAjuste = Val(Format(Val(Format(VBInteresAdministracion + VBInteresCustodia + VBInteresInteresDividido + VBInteresIvaInteres, "000000000000000.00")) - _
                         Val(Format(VBonificacion, "000000000000000.00")), "000000000000000.00"))
               VBInteresInteresDividido = VBInteresInteresDividido - VAjuste
               '----- Resto Bonificación
               VInteresAlmacenaje = Val(Format(D1!Almacenaje, "000000000000000.00"))
               VInteresAdministracion = Val(Format(D1!Administracion - VBInteresAdministracion, "000000000000000.00"))
               VInteresCustodia = Val(Format(D1!Custodia - VBInteresCustodia, "000000000000000.00"))
               VInteresInteresDividido = Val(Format(D1!InteresDividido - VBInteresInteresDividido, "000000000000000.00"))
               VInteresIvaInteres = Val(Format(D1!IvaInteres - VBInteresIvaInteres, "000000000000000.00"))
            End If
            '----- Cantidad de Pagos
            VValores(IDias, 8) = VValores(IDias, 8) + 1
            '----- Monto de Pago Total
            VValores(IDias, 9) = VValores(IDias, 9) + D1!Prestamo + VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
            '----- Capital Pagado
            VValores(IDias, 10) = VValores(IDias, 10) + D1!Prestamo
            '----- Almacenaje
            VValores(IDias, 11) = VValores(IDias, 11) + VInteresAlmacenaje
            '----- Interes
            VValores(IDias, 12) = VValores(IDias, 12) + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido
            '----- IVA Interes
            VValores(IDias, 13) = VValores(IDias, 13) + VInteresIvaInteres
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '*********************************************
   '*      R e c a r g o s   d e l   D í a      *
   '*********************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(ImportePagado) AS SumaImporte FROM SICAEPagosAcumulados " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'A' AND " & _
               "TipoPago IN (1,4,6,11,12,13,14) AND " & _
               "FechaMovimiento = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 14) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '*******************************************************
   '*      E x t e m p o r á n e a s   d e l   D í a      *
   '*******************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(LiquidacionCapitalExtemporanea + LiquidacionComisionExtemporanea) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "EstatusExtemporanea = 'LE' AND " & _
               "FechaExtemporanea = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 16) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 17) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '*******************************************************************************************
   '*      A d j u d i c a c i o n e s   d e l   D í a    T R A D I C I O N A L    O R O      *
   '*******************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'EN' AND " & _
               "NoCategoria IN (1,2,3,4,6,7) AND " & _
               "TipoPrestamo = 'TR' AND " & _
               "FechaEnajenacion = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 16) = VValores(IDias, 16) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 17) = VValores(IDias, 17) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '***********************************************************************************************
   '*      A d j u d i c a c i o n e s   d e l   D í a    P A G O S   T O T A L E S    O R O      *
   '***********************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'EN' AND " & _
               "NoCategoria IN (1,2,3,4,6,7) AND " & _
               "TipoPrestamo = 'PF' AND " & _
               "FechaEnajenacion = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 16) = VValores(IDias, 16) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 17) = VValores(IDias, 17) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '***********************************************************************************************
   '*      A d j u d i c a c i o n e s   d e l   D í a    P A G O S   P A G A D A S    O R O      *
   '***********************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
         "FROM SICAEBoletas " & _
         "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                    "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
         "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "SICAEBoletas.NoCategoria IN (1,2,3,4,6,7) AND " & _
               "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
               "SICAEBoletas.Estatus = 'EN' AND " & _
               "SICAEBoletas.FechaEnajenacion = '" & VFechaProceso & "'"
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
            VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '----- Resto Adjudicaciones PAGADAS
   VValores(IDias, 17) = VValores(IDias, 17) - VAdjudicacionPAGADA
   '**********************************************************************
   '*      P E R D I D O S   d e l   D í a    T R A D I C I O N A L      *
   '**********************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'EN' AND " & _
               "NoCategoria IN (5) AND " & _
               "TipoPrestamo = 'TR' AND " & _
               "FechaEnajenacion = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 18) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 19) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '**************************************************************************
   '*      P E R D I D O S   d e l   D í a    P A G O S   T O T A L E S      *
   '**************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'EN' AND " & _
               "NoCategoria IN (5) AND " & _
               "TipoPrestamo = 'PF' AND " & _
               "FechaEnajenacion = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 18) = VValores(IDias, 18) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 19) = VValores(IDias, 19) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '**************************************************************************
   '*      P E R D I D O S   d e l   D í a    P A G O S   P A G A D A S      *
   '**************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
         "FROM SICAEBoletas " & _
         "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                    "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
         "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
               "SICAEBoletas.NoCategoria IN (5) AND " & _
               "SICAEBoletas.Estatus = 'EN' AND " & _
               "SICAEBoletas.FechaEnajenacion = '" & VFechaProceso & "'"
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
            VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '----- Resto Adjudicaciones PAGADAS
   VValores(IDias, 19) = VValores(IDias, 19) - VAdjudicacionPAGADA
   '************************************************************
   '*      P r é s t a m o s   d e l   D í a    P A G O S      *
   '************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "TipoPrestamo = 'PF' AND " & _
               "Estatus <> 'CA' AND " & _
               "Estatus <> 'CI' AND " & _
               "Estatus <> 'CN' AND " & _
               "FechaBoleta = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 20) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '************************************************************************
   '*      P r é s t a m o s   d e l   D í a    T R A D I C I O N A L      *
   '************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "TipoPrestamo = 'TR' AND " & _
               "Estatus <> 'CA' AND " & _
               "Estatus <> 'CI' AND " & _
               "Estatus <> 'CN' AND " & _
               "FechaBoleta = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 21) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*********************************************************************************************************************
   '*      G a s t o s    G e n e r a l e s   P e n d i e n t e s    m e n o s    C A R T E R A    A N T E R I O R      *
   '*********************************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosGenerales " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "FechaGasto <= '" & VFechaProceso & "' AND " & _
               "NoConcepto <> 35 AND " & _
               "Estatus = 'A' AND " & _
               "Pagado = 'NO'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 24) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '*********************************************************************
   '*      S a l d o   d e   C a j a   G e n e r a l   C A J A   1      *
   '*********************************************************************
   VValores(IDias, 25) = DameSaldoCaja(1)
   '**********************************************************************************
   '*      S u m a   d e   A l m a c e n a j e,   I n t e r e s e s   e   I V A      *
   '**********************************************************************************
   VValores(IDias, 27) = VValores(IDias, 11) + VValores(IDias, 12) + VValores(IDias, 13)
   '***************************************************************************************
   '*      P r é s t a m o s   V i g e n t e s   N O   V E N C I D O S     P A G O S      *
   '***************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "TipoPrestamo = 'PF' AND " & _
               "FechaBoleta <= '" & VFechaProceso & "' AND " & _
               "Estatus = 'PE'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VUniversoPF = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '----- Obtengo Vencido Total PAGOS
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "FechaVencimiento < '" & VFechaProceso & "' AND " & _
               "Estatus = 'PE'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VVencidosPF = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '----- Determino Préstamos Vigentes NO Vencidos
   VValores(IDias, 28) = VUniversoPF - VVencidosPF
   '***************************************************************************************************
   '*      P r é s t a m o s   V i g e n t e s   N O   V E N C I D O S     T R A D I C I O N A L      *
   '***************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "FechaBoleta <= '" & VFechaProceso & "' AND " & _
               "Estatus = 'PE' AND " & _
               "TipoPrestamo = 'TR'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VUniversoTR = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '----- Vencido Tradicional
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'PE' AND " & _
               "FechaVencimiento < '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VVencidosTR = VVencidosTR + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '----- Determino Préstamos Vigentes NO Vencidos
   VValores(IDias, 28) = VValores(IDias, 28) + (VUniversoTR - VVencidosTR)
   '*****************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     P A G O S    E n t r e   1   y   1 5   D í a s      *
   '*****************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
              "(FechaVencimiento >= '" & VFechaVencido01 & "' AND " & _
               "FechaVencimiento <= '" & VFechaVencido15 & "') AND " & _
               "Estatus = 'PE'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 29) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*****************************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    E n t r e   1   y   1 5   D í a s      *
   '*****************************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'PE' AND " & _
              "(FechaVencimiento >= '" & VFechaVencido01 & "' AND " & _
               "FechaVencimiento <= '" & VFechaVencido15 & "')"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
       VValores(IDias, 29) = VValores(IDias, 29) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*******************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     P A G O S    E n t r e   1 5   y   2 5   D í a s      *
   '*******************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
              "(FechaVencimiento > '" & VFechaVencido15 & "' AND " & _
               "FechaVencimiento <= '" & VFechaVencido25 & "') AND " & _
               "Estatus = 'PE'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 30) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*******************************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    E n t r e   1 5   y   2 5   D í a s      *
   '*******************************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'PE' AND " & _
              "(FechaVencimiento > '" & VFechaVencido15 & "' AND " & _
               "FechaVencimiento <= '" & VFechaVencido25 & "')"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
       VValores(IDias, 30) = VValores(IDias, 30) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*******************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     P A G O S    M a y o r e s   d e   2 5   D í a s      *
   '*******************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "FechaVencimiento > '" & VFechaVencido25 & "' AND " & _
               "Estatus = 'PE'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 31) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*******************************************************************************************************************
   '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    M a y o r e s   d e   2 5   D í a s      *
   '*******************************************************************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus = 'PE' AND " & _
               "FechaVencimiento > '" & VFechaVencido25 & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
       VValores(IDias, 31) = VValores(IDias, 31) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
   End If
   '*************************************************
   '*      C a p i t a l   d e   T r a b a j o      *
   '*************************************************
   VValores(IDias, 33) = CapitalTrabajoGLOBAL
   '*********************************************************
   '*      C o m p r a s   d e   O r o   y   P l a t a      *
   '*********************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(Folio) AS Folios, Sum(Total) AS SumaImporte FROM SICAEOroPlataGeneral " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Estatus IN ('V', 'S') AND " & _
               "FechaMovimiento = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 34) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 35) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '*********************************************************
   '*      V e n t a s   d e   E l e c t r ó n i c o s      *
   '*********************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Count(FolioRemision) AS Folios, Sum(TotalPagar) AS SumaImporte FROM SICAEVentasElectronicosGeneral " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "TipoVenta = 'T' AND " & _
               "Estatus IN ('A','E') AND " & _
               "FechaMovimiento = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 36) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
      VValores(IDias, 37) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
   End If
   '----- Obtengo Separado y Pagos de Electrónicos
   Set D1 = New ADODB.Recordset
   Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar , SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
         "FROM SICAEVentasElectronicosGeneral " & _
         "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                    "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
         "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
               "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
               "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      D1.MoveFirst
      While Not D1.EOF
            '----- Acumulo Importe y Folios
            VValores(IDias, 36) = VValores(IDias, 36) + 1
            VValores(IDias, 37) = VValores(IDias, 37) + IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '----- Obtengo Liquidaciones de Separado de Electrónicos
   Set D1 = New ADODB.Recordset
   Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
         "FROM SICAEVentasElectronicosGeneral " & _
         "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                    "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
         "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
               "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
               "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      D1.MoveFirst
      While Not D1.EOF
            '----- Acumulo Importe
            VValores(IDias, 36) = VValores(IDias, 36) + 1
            VValores(IDias, 37) = VValores(IDias, 37) + IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000000.00")))
            '----- Siguiente Registro
            D1.MoveNext
      Wend
   End If
   '*****************************
   '*      A b o n i t o s      *
   '*****************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEAbonitos " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Aplicado = 'NO'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 38) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '*********************************************************************
   '*      P r é s t a m o s   d e   C o m p r a s   d e l   D í a      *
   '*********************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Periodo = 1 AND " & _
               "NoCategoria = 1 AND " & _
               "TipoPrestamo = 'TR' AND " & _
               "Estatus <> 'CA' AND " & _
               "Estatus <> 'CI' AND " & _
               "Estatus <> 'CN' AND " & _
               "FechaBoleta = '" & VFechaProceso & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 39) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '*************************************************************************
   '*      P r é s t a m o s   d e   C o m p r a s   A C U M U L A D O      *
   '*************************************************************************
   Select Case Weekday(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)))
          Case Is = 1     '----- DOMINGO
               VFechaInicioMes = VFechaProceso
          Case Is = 2     '----- LUNES
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 1, "yyyymmdd")
          Case Is = 3     '----- MARTES
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 2, "yyyymmdd")
          Case Is = 4     '----- MIERCOLES
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 3, "yyyymmdd")
          Case Is = 5     '----- JUEVES
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 4, "yyyymmdd")
          Case Is = 6     '----- VIERNES
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 5, "yyyymmdd")
          Case Is = 7     '----- SABADO
               VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 6, "yyyymmdd")
   End Select
   Set D1 = New ADODB.Recordset
   Sql = "SELECT Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "Periodo = 1 AND " & _
               "NoCategoria = 1 AND " & _
               "TipoPrestamo = 'TR' AND " & _
               "Estatus <> 'CA' AND " & _
               "Estatus <> 'CI' AND " & _
               "Estatus <> 'CN' AND " & _
              "(FechaBoleta >= '" & VFechaInicioMes & "' AND " & _
               "FechaBoleta <= '" & VFechaProceso & "')"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = False Then
      VValores(IDias, 40) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
   End If
   '***************************************************************
   '*                                                             *
   '*      G r a b o    R e g i s t r o    A C U M U L A D O      *
   '*                                                             *
   '***************************************************************
   Set D1 = New ADODB.Recordset
   Sql = "SELECT * FROM SICAEMovimientosDiarios WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Fecha = '" & Format(VFecha, "yyyymmdd") & "'"
   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
   If Datavacio(D1, "") = True Then
      '----- Inserto por Primera Vez
      Sql = "INSERT INTO SICAEMovimientosDiarios(NoSucursal, Fecha, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, " & _
            "Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Valor28, Valor29, Valor30, Valor31, Valor32, Valor33, Valor34, Valor35, Valor36, Valor37, Valor38, Valor39, Valor40) " & _
            "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFecha, "yyyymmdd") & "', " & VValores(IDias, 1) & ", " & VValores(IDias, 2) & ", " & VValores(IDias, 3) & ", " & VValores(IDias, 4) & ", " & VValores(IDias, 5) & ", " & VValores(IDias, 6) & ", " & _
            VValores(IDias, 7) & ", " & VValores(IDias, 8) & ", " & VValores(IDias, 9) & ", " & VValores(IDias, 10) & ", " & VValores(IDias, 11) & ", " & VValores(IDias, 12) & ", " & VValores(IDias, 13) & ", " & VValores(IDias, 14) & ", " & VValores(IDias, 15) & ", " & _
            VValores(IDias, 16) & ", " & VValores(IDias, 17) & ", " & VValores(IDias, 18) & ", " & VValores(IDias, 19) & ", " & VValores(IDias, 20) & ", " & VValores(IDias, 21) & ", " & VValores(IDias, 22) & ", " & VValores(IDias, 23) & ", " & VValores(IDias, 24) & ", " & _
            VValores(IDias, 25) & ", " & VValores(IDias, 26) & ", " & VValores(IDias, 27) & ", " & VValores(IDias, 28) & ", " & VValores(IDias, 29) & ", " & VValores(IDias, 30) & ", " & VValores(IDias, 31) & ", " & VValores(IDias, 32) & ", " & VValores(IDias, 33) & ", " & _
            VValores(IDias, 34) & ", " & VValores(IDias, 35) & ", " & VValores(IDias, 36) & ", " & VValores(IDias, 37) & ", " & VValores(IDias, 38) & ", " & VValores(IDias, 39) & ", " & VValores(IDias, 40) & ")"
      Else
      '----- Se actualiza Registro
      Sql = "UPDATE SICAEMovimientosDiarios SET Valor01 = " & VValores(IDias, 1) & ", Valor02 = " & VValores(IDias, 2) & ", Valor03 = " & VValores(IDias, 3) & ", " & _
                                               "Valor04 = " & VValores(IDias, 4) & ", Valor05 = " & VValores(IDias, 5) & ", Valor06 = " & VValores(IDias, 6) & ", " & _
                                               "Valor07 = " & VValores(IDias, 7) & ", Valor08 = " & VValores(IDias, 8) & ", Valor09 = " & VValores(IDias, 9) & ", " & _
                                               "Valor10 = " & VValores(IDias, 10) & ", Valor11 = " & VValores(IDias, 11) & ", Valor12 = " & VValores(IDias, 12) & ", " & _
                                               "Valor13 = " & VValores(IDias, 13) & ", Valor14 = " & VValores(IDias, 14) & ", Valor15 = " & VValores(IDias, 15) & ", " & _
                                               "Valor16 = " & VValores(IDias, 16) & ", Valor17 = " & VValores(IDias, 17) & ", Valor18 = " & VValores(IDias, 18) & ", " & _
                                               "Valor19 = " & VValores(IDias, 19) & ", Valor20 = " & VValores(IDias, 20) & ", Valor21 = " & VValores(IDias, 21) & ", " & _
                                               "Valor22 = " & VValores(IDias, 22) & ", Valor23 = " & VValores(IDias, 23) & ", Valor24 = " & VValores(IDias, 24) & ", " & _
                                               "Valor25 = " & VValores(IDias, 25) & ", Valor26 = " & VValores(IDias, 26) & ", Valor27 = " & VValores(IDias, 27) & ", " & _
                                               "Valor28 = " & VValores(IDias, 28) & ", Valor29 = " & VValores(IDias, 29) & ", Valor30 = " & VValores(IDias, 30) & ", " & _
                                               "Valor31 = " & VValores(IDias, 31) & ", Valor32 = " & VValores(IDias, 32) & ", Valor33 = " & VValores(IDias, 33) & ", " & _
                                               "Valor34 = " & VValores(IDias, 34) & ", Valor35 = " & VValores(IDias, 35) & ", Valor36 = " & VValores(IDias, 36) & ", " & _
                                               "Valor37 = " & VValores(IDias, 37) & ", Valor38 = " & VValores(IDias, 38) & ", Valor39 = " & VValores(IDias, 39) & ", " & _
                                               "Valor40 = " & VValores(IDias, 40) & " " & _
                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Fecha = '" & Format(VFecha, "yyyymmdd") & "'"
   End If
   SCONEXION.Execute (Sql)
End Sub
