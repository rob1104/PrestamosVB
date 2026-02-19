VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBSoporteAdministrativoReconstruirCartera 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Configuración: Soporte Administrativo: Reconstruir Saldos de Cartera"
   ClientHeight    =   2265
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9105
   Icon            =   "SisCasaEmpeño030602.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   9105
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1335
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   9015
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño030602.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño030602.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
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
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   8595
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   780
         Width           =   8655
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
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3060
         TabIndex        =   7
         Top             =   360
         Width           =   1695
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   9105
      _ExtentX        =   16060
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F6 Confirmar        "
            Object.ToolTipText     =   "Proceso de Construcción de Saldos de Cartera"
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
      Left            =   180
      Top             =   2700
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
            Picture         =   "SisCasaEmpeño030602.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":3C7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":3F96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":42B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":45CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":48E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":4BFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":4F18
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":57F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030602.frx":5C44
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
Attribute VB_Name = "MBSoporteAdministrativoReconstruirCartera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 '*********************************************************************************************************
'
'   FORMA       : MBSoporteAdministrativoReconstruirCartera
'   ARCHIVO     : SisCasaEmpeño030602.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: SOPORTE ADMINISTRATIVO: RECONSTRUIR SALDOS DE CARTERA
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 04-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*********************************************************************************************************
Option Explicit
Dim VFechaCierre As String
Dim VFechaCartera As String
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
    '----- Determino Fecha de Inicio y Termino
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Fechas de Selección
                If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
                   MensajeError "Rango de Fechas Inválido"
                   Fecha(0).SetFocus
                   Exit Sub
                End If
                '----- Construir Saldos de Cartera
                If Siono("Desea Continuar con el Proceso de" & Salto & "Reconstrucción de Saldos de Cartera ?") = True Then
                   '----- Establezco Controles
                   Fecha(0).Enabled = False
                   Fecha(1).Enabled = False
                   Fecha(0).BackColor = WHITE
                   Fecha(1).BackColor = WHITE
                   CatFechas(0).Enabled = False
                   CatFechas(1).Enabled = False
                   DoEvents
                   Screen.MousePointer = 11
                   '********************************************
                   '*                                          *
                   '*     PROCESO DE CORRIMIENTO DE SALDOS     *
                   '*                                          *
                   '*               C A R T E R A              *
                   '*                                          *
                   '********************************************
                   '----- Determino Fecha Inicial de Cartera
                   VFechaCartera = Fecha(0).Text
                   '----- Determino Fecha Final de Cartera
                   VFechaCierre = Fecha(1).Text
                   '----- Calculo Días de Corrimiento de Saldos de Cartera
                   Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaCartera)
                   Avance.Cls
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
                       '----- Barra de Avance
                       If Registros <> 0 Then
                          If Vacio(VFechaBuscar) = "N" Then
                             UpdateStatus NARANJA, "GENERACION CARTERA:   " & Format(Mid(VFechaBuscar, 7, 2) + "/" + Mid(VFechaBuscar, 5, 2) + "/" + Mid(VFechaBuscar, 1, 4), "dd-mmm-yyyy") & "     " & Format(IDias, "##,##0") & " / " & Format(Registros, "##,##0") & "        ", Avance, IDias / Registros, True
                          End If
                       End If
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
                              '----- Recorro todos los registros seleccionados
                              While Not D1.EOF
                                    '----- Agrego Comisión de ReEstructura de Préstamo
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
                              VCantidades(89) = IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                           End If
                           '----- Obtengo Cancelación de Comisión por ReEstructura de Préstamo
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
                           '***********************************************
                           '*                                             *
                           '*     C A L C U L O    D E    S A L D O S     *
                           '*                                             *
                           '***********************************************
                           '----- Calculo Ajuste Final
                           VVAjusteFinal(ICategoria) = VCantidades(32) - (VCantidades(33) + VCantidades(34))
                           '----- Calculo Cartera
                           VVSaldoFinalCapitalPrestamos(ICategoria) = VCantidades(1) + VCantidades(3) + VCantidades(56)
                           VVSaldoFinalCapitalPagos(ICategoria) = VCantidades(75) + VCantidades(5) + VCantidades(9) + VCantidades(27) + VCantidades(42) + VCantidades(44) + VCantidades(59) + VCantidades(61) + VCantidades(71)
                           VVSaldoFinalInteresPrestamos(ICategoria) = VCantidades(2) + VCantidades(4) + VCantidades(57)
                           VVSaldoFinalInteresPagos(ICategoria) = VCantidades(76) - VCantidades(89) + (VCantidades(6) + VVAjusteFinal(ICategoria)) + VCantidades(10) + (VCantidades(31) - VComisionPP) + VCantidades(35) + VCantidades(28) + VCantidades(29) + VCantidades(43) + VCantidades(45) + VCantidades(46) + VCantidades(60) + VCantidades(62) + VCantidades(72) + VCantidades(73)
                           '------ Inserto Saldo Final de Cartera
                           Dim D0 As ADODB.Recordset
                           Set D0 = New ADODB.Recordset
                           Sql = "SELECT * FROM SICAESaldosCartera WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "Fecha = '" & VFechaBuscar & "' AND " & _
                                                                        "NoCategoria = " & ICategoria
                           D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                           If Datavacio(D0, "") = False Then
                              '----- Solo Actualizo Saldos
                              Sql = "UPDATE SICAESaldosCartera SET CapitalPrestamos = " & VVSaldoFinalCapitalPrestamos(ICategoria) & ", " & _
                                                                  "InteresPrestamos = " & VVSaldoFinalInteresPrestamos(ICategoria) & ", " & _
                                                                  "CapitalPagos = " & VVSaldoFinalCapitalPagos(ICategoria) & ", " & _
                                                                  "InteresPagos = " & VVSaldoFinalInteresPagos(ICategoria) & " " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "Fecha = '" & VFechaBuscar & "' AND " & _
                                          "NoCategoria = " & ICategoria
                           Else
                              '----- Inserto Saldo por Primera Vez
                              Sql = "INSERT INTO SICAESaldosCartera(NoSucursal, Fecha, NoCategoria, CapitalPrestamos, InteresPrestamos, CapitalPagos, InteresPagos) " & _
                                    "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & ICategoria & ", " & VVSaldoFinalCapitalPrestamos(ICategoria) & ", " & VVSaldoFinalInteresPrestamos(ICategoria) & ", " & VVSaldoFinalCapitalPagos(ICategoria) & ", " & VVSaldoFinalInteresPagos(ICategoria) & ")"
                           End If
                           '----- Ejecuto Query
                           SCONEXION.Execute (Sql)
                       Next ICategoria
                   Next IDias
                   '----- Despliego Proceso Terminado
                   Screen.MousePointer = 0
                   Mensaje "El Proceso de RECONSTRUCCION DE SALDOS DE CARTERA terminó Exitosamente"
                   Unload Me
                   Exit Sub
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Reconstruir Saldos de Cartera
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
