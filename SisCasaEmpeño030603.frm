VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBSoporteAdministrativoReconstruirMonedaNacional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Configuración: Soporte Administrativo: Reconstruir Saldos de Moneda Nacional"
   ClientHeight    =   2265
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9105
   Icon            =   "SisCasaEmpeño030603.frx":0000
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
         Picture         =   "SisCasaEmpeño030603.frx":030A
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
         Picture         =   "SisCasaEmpeño030603.frx":0614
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
      ButtonWidth     =   3360
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar         "
            Object.ToolTipText     =   "Proceso de Construcción de Saldos de Moneda Nacional"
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
      Left            =   240
      Top             =   2460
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
            Picture         =   "SisCasaEmpeño030603.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":3C7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":3F96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":42B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":45CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":48E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":4BFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":4F18
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":57F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030603.frx":5C44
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
Attribute VB_Name = "MBSoporteAdministrativoReconstruirMonedaNacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'******************************************************************************************************************
'
'   FORMA       : MBSoporteAdministrativoReconstruirMonedaNacional
'   ARCHIVO     : SisCasaEmpeño030603.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: SOPORTE ADMINISTRATIVO: RECONSTRUIR SALDOS DE MONEDA NACIONAL
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 27-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'******************************************************************************************************************
Option Explicit
Dim VFechaCierre As String
Dim IDias As Integer
Dim VFechaMonedaNacional As String
Dim VSaldoInicial As Double
Dim VSaldoFinal As Double
Dim VCantidades(80) As Double
Dim VFechaBuscar As String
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
                '----- Construir Saldos de Moneda Nacional
                If Siono("Desea Continuar con el Proceso de" & Salto & "Reconstrucción de Saldos de Moneda Nacional ?") = True Then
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
                   '*      M O N E D A    N A C I O N A L      *
                   '*                                          *
                   '********************************************
                   '----- Determino Fecha Inicial de Moneda Nacional
                   VFechaMonedaNacional = Format(Fecha(0).Text, "dd/mm/yyyy")
                   '----- Determino Fecha Final de Cierre
                   VFechaCierre = Format(Fecha(1).Text, "dd/mm/yyyy")
                   '----- Determino Saldo Inicial
                   VSaldoInicial = DameSaldosMonedaNacional(NoSucursalGLOBAL, Format(CDate(VFechaMonedaNacional) - 1, "yyyymmdd"))
                   '----- Calculo Días de Funcionamiento de la Sucursal
                   Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaMonedaNacional)
                   VSaldoFinal = 0
                   Avance.Cls
                   '----- Recorro todos los Días necesarios
                   For IDias = 0 To Registros
                       '----- Barra de Avance
                       If Registros <> 0 Then
                          UpdateStatus NARANJA, "GENERACION MONEDA NACIONAL  ", Avance, IDias / Registros, True
                       End If
                       '----- Inicializo Cantidades
                       For I = 1 To 80: VCantidades(I) = 0: Next I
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
                                "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                                "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                      "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                      "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                      "SICAEBoletas.Estatus = 'FC' AND " & _
                                      "SICAEPagosFijos.Estatus = 'PT'"
                       Else
                          Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                "FROM SICAEMovimientosCaja " & _
                                "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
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
                       '----- Obtengo Pagos por Liquidación de Adjudicación
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante FROM SICAEBoletasLiquidacionAdjudicacion " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPrestamo = 'PF' AND " & _
                                   "FechaLiquidacion = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(21) = IIf(IsNull(D1!SumaCapitalRestante), 0, D1!SumaCapitalRestante)
                          VCantidades(22) = IIf(IsNull(D1!SumaComisionProporcional), 0, D1!SumaComisionProporcional)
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
                       '----- Obtengo Comisión por ReEstructura de Préstamo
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
                                   "SICAEVentasJoyeriaPagos.Modo IN ('V','B','D','M') AND " & _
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
                       '*************************************************
                       '*                                               *
                       '*     P A G O S    D E    S E R V I C I O S     *
                       '*                                               *
                       '*************************************************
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
                          Sql = "INSERT INTO SICAESaldosMonedaNacional(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(40) & ", " & VSaldoFinal & ")"
                       Else
                          Sql = "UPDATE SICAESaldosMonedaNacional SET SaldoInicial = " & VCantidades(40) & ", " & _
                                                                     "SaldoFinal = " & VSaldoFinal & " " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "Fecha = '" & VFechaBuscar & "'"
                       End If
                       SCONEXION.Execute (Sql)
                   Next IDias
                   '----- Despliego Proceso Terminado
                   Screen.MousePointer = 0
                   Mensaje "El Proceso de RECONSTRUCCION DE SALDOS DE MONEDA NACIONAL terminó Exitosamente"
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
           Case Is = 1  '----- Reconstruir Saldos de Moneda Nacional
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
