VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosSaldosBoletas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Saldos de Boletas"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7725
   Icon            =   "SisCasaEmpeño0208020114.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   7725
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   7635
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5220
         Picture         =   "SisCasaEmpeño0208020114.frx":030A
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
         Picture         =   "SisCasaEmpeño0208020114.frx":0614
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
         Left            =   3960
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
         Left            =   3000
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   7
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
      ScaleWidth      =   7575
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1800
      Width           =   7635
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   7725
      _ExtentX        =   13626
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
            Caption         =   "         F6 Confirmar         "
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
      Top             =   2520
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
            Picture         =   "SisCasaEmpeño0208020114.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020114.frx":34DA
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
Attribute VB_Name = "MBReportesDiariosSaldosBoletas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosSaldosBoletas
'   ARCHIVO     : SisCasaEmpeño0208020114.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: SALDOS DE BOLETAS
'   FECHA INICIO: 16-JUN-2011
'   FECHA U.MOD.: 05-JUL-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VAjusteFinal As Double
Dim VAjusteFinalPAGOS As Double
Dim VAjusteFinalPAGOSPc As Double
Dim VPrestamo As Double
Dim VComision As Double
Dim VPagos As Double
Dim VVPagos As Double
Dim VBonificaciones As Double
Dim VVBonificaciones As Double
Dim VAdjudicacion As Double
Dim VVAdjudicacion As Double
Dim VSaldoInicial As Double
Dim VSaldoFinal As Double
Dim VCapitalRecuperado As Double
Dim VInteresCobrado As Double
Dim VAdjudicacionPAGADA As Double
Dim VCapital As Double
Dim VInteres As Double
Dim VImporte As Double
Dim VAjuste As Double
Dim FE(2, 2) As String
Dim IFecha As Integer
Dim SqlFecha(2) As String
Dim VMesBoleta As String
Dim VFechaInicial As String
Dim VEstatus As String
Dim VVVPrestamo As Double
Dim VVVInteres As Double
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
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM SaldosBoletasBUFFER")
    '----- Determino Rangos de Fechas
    FE(1, 1) = Format(Fecha(0).Text, "yyyymmdd")
    FE(1, 2) = Format(Fecha(1).Text, "yyyymmdd")
    SqlFecha(1) = " AND Estatus <> 'CA' AND Estatus <> 'CI' AND Estatus <> 'CN' "
    FE(2, 1) = DameFechaBoletaMasAntigua(NoSucursalGLOBAL)
    FE(2, 2) = Format(CDate(Fecha(0).Text) - 1, "yyyymmdd")
    SqlFecha(2) = " AND Estatus <> 'CA' AND Estatus <> 'CI' AND Estatus <> 'CN' "
    '----- Hago los 2 Recorridos
    For IFecha = 1 To 2
        '----- Valido si hay un Segundo Rango
        If IFecha = 2 Then
           If Val(FE(2, 1)) >= Val(FE(1, 1)) Then
              Exit For
           End If
        End If
        '----- Selecciono Boletas Generadas en el Rango de Fechas
        Set D1 = New ADODB.Recordset
        Sql = "SELECT * FROM SICAEBoletas " & _
              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "(FechaBoleta >= '" & FE(IFecha, 1) & "' AND " & _
                    "FechaBoleta <= '" & FE(IFecha, 2) & "') " & SqlFecha(IFecha) & " " & _
                    "ORDER BY FechaBoleta"
        D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
        If Datavacio(D1, "") = False Then
           '----- Obtengo Cantidad de Registros a Recorrer
           D1.MoveLast
           Registros = D1.RecordCount
           D1.MoveFirst
           Contador = 0
           '----- Recorro todos los registros seleccionados
           While Not D1.EOF
                 '----- Barra de Avance
                 Contador = Contador + 1
                 If IFecha = 1 Then
                    UpdateStatus NARANJA, "SALDOS DE BOLETAS PERIODO  ", Avance, Contador / Registros, True
                 Else
                    UpdateStatus NARANJA, "SALDOS DE BOLETAS ANTERIORES  ", Avance, Contador / Registros, True
                 End If
                 '----- Construyo Valores
                 'VPrestamo = D1!Prestamo
                 'VComision = D1!Almacenaje + D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres
                 VPrestamo = D1!Prestamo + D1!Almacenaje
                 VComision = D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres
                 VPagos = 0: VBonificaciones = 0: VAdjudicacion = 0: VAjusteFinalPAGOS = 0: VAdjudicacionPAGADA = 0: VAjusteFinalPAGOSPc = 0
                 '***********************************************
                 '*      B O L E T A S    D E    P A G O S      *
                 '***********************************************
                 If D1!TipoPrestamo = "PF" Then
                    '***********************
                    '*      P A G O S      *
                    '***********************
                    Set D2 = New ADODB.Recordset
                    If PlataformaDATOS = "ACCESS" Then
                       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, " & _
                                    "SICAEBoletas.NoCategoria, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, " & _
                                    "SICAEMovimientosCaja.Importe, SICAEPagosFijos.PAlmacenaje, SICAEMovimientosCaja.IvaIC, " & _
                                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                                    "SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.FechaMovimiento " & _
                             "FROM (SICAEMovimientosCaja " & _
                             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                   "SICAEMovimientosCaja.Folio = " & D1!Folio & " AND " & _
                                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & FE(IFecha, 1) & "' AND " & _
                                    "SICAEMovimientosCaja.FechaMovimiento <= '" & FE(IFecha, 2) & "') AND " & _
                                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
                    Else
                       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, " & _
                                    "SICAEBoletas.NoCategoria, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, " & _
                                    "SICAEMovimientosCaja.Importe, SICAEPagosFijos.PAlmacenaje, SICAEMovimientosCaja.IvaIC, " & _
                                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                                    "SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.FechaMovimiento " & _
                             "FROM SICAEMovimientosCaja " & _
                             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                   "SICAEMovimientosCaja.Folio = " & D1!Folio & " AND " & _
                                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                   "(SICAEMovimientosCaja.FechaMovimiento >= '" & FE(IFecha, 1) & "' AND " & _
                                    "SICAEMovimientosCaja.FechaMovimiento <= '" & FE(IFecha, 2) & "') AND " & _
                                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
                    End If
                    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                    If Datavacio(D2, "") = False Then
                       '----- Recorro todos los registros seleccionados
                       While Not D2.EOF
                             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
                             If D2!EstatusBoleta = "FC" And D2!EstatusPagoFijo = "PC" Then
                             Else
                                '----- Obtengo Capital e Interes Recuperado
                                VCapitalRecuperado = D2!Capital
                                VInteresCobrado = D2!InteresCapitalizado
                                '----- Acumulo Valores Finales
                                Select Case D2!EstatusPagoFijo
                                       Case Is = "PT"
                                            '----- Calculo Ajuste de Pagos Terminados
                                            VAjusteFinalPAGOS = D2!Importe - (VCapitalRecuperado + VInteresCobrado)
                                            '----- Acumulo Pagos
                                            VPagos = VPagos + VCapitalRecuperado + VInteresCobrado + VAjusteFinalPAGOS
                                       Case Is = "PC"
                                            '----- Calculo Ajuste de Pago Capital
                                            VAjusteFinalPAGOSPc = VAjusteFinalPAGOSPc + (D2!Importe - VCapitalRecuperado)
                                            '----- Valido Liquidación Anticipada
                                            If D2!EstatusBoleta = "FA" Then
                                               '----- Valido si hay Penalización por Liquidación Anticipada
                                               If ExistePenalizacionLiquidacion(NoSucursalGLOBAL, D1!Folio) = "S" Then
                                                  VPagos = VPagos + VCapitalRecuperado + D2!PAlmacenaje
                                                  VBonificaciones = VBonificaciones + (VInteresCobrado - D2!PAlmacenaje)
                                               Else
                                                  VPagos = VPagos + VCapitalRecuperado
                                                  VBonificaciones = VBonificaciones + VInteresCobrado
                                               End If
                                            Else
                                               VPagos = VPagos + VCapitalRecuperado
                                               VBonificaciones = VBonificaciones + VInteresCobrado
                                            End If
                                       Case Is = "LV"
                                            '----- Liquidación Virtual
                                            VPagos = VPagos + VCapitalRecuperado + VInteresCobrado
                                       Case Is = "AC"
                                            '----- Abono a Capital
                                            VPagos = VPagos + VCapitalRecuperado + VInteresCobrado
                                End Select
                             End If
                             '----- Siguiente Registro
                             D2.MoveNext
                       Wend
                    End If
                    '----- Agrego Bonificacion de Comisiones de CAMBIATE A TRADICIONAL
                    Set D2 = New ADODB.Recordset
                    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.FechaMovimiento, SICAEPagosFijos.Capital, " & _
                          "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
                          "SICAEPagosFijos.PIvaInteres, SICAEPagosFijos.Estatus, SICAEPagosFijos.Interes, SICAEBoletas.Estatus " & _
                          "FROM (SICAEMovimientosCaja INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago AND " & _
                                                                "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                "SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal) " & _
                                                     "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.Folio = SICAEBoletas.Folio AND " & _
                                                                "SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal " & _
                          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                "SICAEMovimientosCaja.Folio = " & D1!Folio & " AND " & _
                               "(SICAEMovimientosCaja.FechaMovimiento >= '" & FE(IFecha, 1) & "' AND " & _
                                "SICAEMovimientosCaja.FechaMovimiento <= '" & FE(IFecha, 2) & "') AND " & _
                                "SICAEPagosFijos.Estatus = 'PC' AND " & _
                                "SICAEBoletas.Estatus = 'FC'"
                    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                    If Datavacio(D2, "") = False Then
                       While Not D2.EOF
                             '----- Acumulo Bonificación
                             VBonificaciones = VBonificaciones + IIf(IsNull(D2!PAlmacenaje), 0, D2!PAlmacenaje) + _
                                                                 IIf(IsNull(D2!PAdministracion), 0, D2!PAdministracion) + _
                                                                 IIf(IsNull(D2!PCustodia), 0, D2!PCustodia) + _
                                                                 IIf(IsNull(D2!PInteresDividido), 0, D2!PInteresDividido) + _
                                                                 IIf(IsNull(D2!PIvaInteres), 0, D2!PIvaInteres)
                             VPagos = VPagos + IIf(IsNull(D2!Capital), 0, D2!Capital)
                             '----- Siguiente Registro
                             D2.MoveNext
                       Wend
                    End If
                 End If
                 '*******************************************************************
                 '*      B O L E T A    T R A D I C I O N A L    V I G E N T E      *
                 '*******************************************************************
                 If D1!TipoPrestamo = "TR" Then
                    If D1!Estatus = "PE" Then
                       '----- Obtengo Pagos
                       VPagos = 0
                       '----- Obtengo Bonificaciones
                       VBonificaciones = 0
                       '----- Obtengo Adjudicacion
                       VAdjudicacion = 0
                    End If
                 End If
                 '***********************************************************************
                 '*      B O L E T A    T R A D I C I O N A L    L I Q U I D A D A      *
                 '***********************************************************************
                 If D1!TipoPrestamo = "TR" Then
                    If D1!Estatus = "LI" Or D1!Estatus = "AC" Or D1!Estatus = "CF" Then
                       '----- Obtengo Pagos
                       Set D2 = New ADODB.Recordset
                       Sql = "SELECT Sum(TotalPagado - RecargosNormal) AS SumaPago, Sum(Importe) AS SumaImporte " & _
                             "FROM SICAEMovimientosCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento IN (4,5,6) AND " & _
                                   "Folio = " & D1!Folio & " AND " & _
                                  "(FechaMovimiento >= '" & FE(IFecha, 1) & "' AND " & _
                                   "FechaMovimiento <= '" & FE(IFecha, 2) & "') AND " & _
                                   "Estatus = 'A'"
                       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D2, "") = False Then
                          If D1!Estatus = "LI" Then
                             '----- Para LIQUIDACION NORMAL
                             If D2!SumaPago > D2!SumaImporte Then
                                VPagos = VPagos + IIf(IsNull(D2!SumaImporte), 0, Val(Format(D2!SumaImporte, "00000000000000.00")))
                             Else
                                VPagos = VPagos + IIf(IsNull(D2!SumaPago), 0, Val(Format(D2!SumaPago, "00000000000000.00")))
                             End If
                          Else
                             '----- Para ABONO A CAPITAL O CAMBIATE A PAGOS
                             VPagos = VPagos + IIf(IsNull(D2!SumaImporte), 0, Val(Format(D2!SumaImporte, "00000000000000.00")))
                          End If
                       End If
                       '----- Obtengo Bonificaciones
                       If D1!Estatus = "LI" Then
                          VBonificaciones = DameBonificacionesTradicionalTOTAL(NoSucursalGLOBAL, D1!Folio, "TR", "'GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION', " & _
                                                                                                                 "'GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL', " & _
                                                                                                                 "'GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS', " & _
                                                                                                                 "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR LIQUIDACION', " & _
                                                                                                                 "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR ABONO CAPITAL', " & _
                                                                                                                 "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR CAMBIO PAGOS'", FE(IFecha, 1), FE(IFecha, 2))
                       End If
                    End If
                 End If
                 '************************************************
                 '*      B O L E T A    A D J U D I C A D A      *
                 '************************************************
                 If D1!Estatus = "EN" Then
                    '***********************************
                    '*      T R A D I C I O N A L      *
                    '***********************************
                    If D1!TipoPrestamo = "TR" Then
                       '----- Obtengo Adjudicacion
                       If Val(D1!FechaEnajenacion) >= Val(FE(IFecha, 1)) And Val(D1!FechaEnajenacion) <= Val(FE(IFecha, 2)) Then
                          VAdjudicacion = VPrestamo + VComision
                       End If
                    End If
                    '***********************
                    '*      P A G O S      *
                    '***********************
                    If D1!TipoPrestamo = "PF" Then
                       '----- Obtengo Adjudicaciones PAGADAS
                       Set D2 = New ADODB.Recordset
                       Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                                    "SICAEMovimientosCaja.FechaMovimiento " & _
                             "FROM SICAEBoletas " & _
                             "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                        "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                             "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & FE(IFecha, 1) & "' AND " & _
                                   "SICAEMovimientosCaja.FechaMovimiento <= '" & FE(IFecha, 2) & "') AND " & _
                                   "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                                   "SICAEBoletas.Estatus = 'EN' AND " & _
                                   "SICAEBoletas.Folio = " & D1!Folio & " AND " & _
                                  "(SICAEBoletas.FechaEnajenacion >= '" & FE(IFecha, 1) & "' AND " & _
                                   "SICAEBoletas.FechaEnajenacion <= '" & FE(IFecha, 2) & "')"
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
                                VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
                                '----- Siguiente Registro
                                D2.MoveNext
                          Wend
                       End If
                       '----- Obtengo Adjudicaciones TOTALES
                       Set D2 = New ADODB.Recordset
                       Sql = "SELECT Sum(Prestamo + Interes) AS SumaTotal FROM SICAEBoletas " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPrestamo = 'PF' AND " & _
                                   "Estatus = 'EN' AND " & _
                                  "(FechaEnajenacion >= '" & FE(IFecha, 1) & "' AND " & _
                                   "FechaEnajenacion <= '" & FE(IFecha, 2) & "') AND " & _
                                   "Folio = " & D1!Folio
                       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D2, "") = False Then
                          VAdjudicacion = IIf(IsNull(D2!SumaTotal), 0, Val(Format(D2!SumaTotal, "000000000000.00"))) - VAdjudicacionPAGADA
                       End If
                    End If
                 End If
                 '********************************************************
                 '*      A J U S T E    T R A D I C I O N A L    LI      *
                 '********************************************************
                 If D1!Estatus = "LI" Then
                    If D1!TipoPrestamo = "TR" Then
                       If VBonificaciones = 0 Then
                          If VPagos <> 0 Then
                             VAjusteFinal = Val(Format((VPrestamo + VComision) - VPagos, "000000000000000.00"))
                             VComision = VComision - VAjusteFinal
                          End If
                       End If
                    End If
                 End If
                 '**********************************************************
                 '*      C A L C U L O     S A L D O    I N I C I A L      *
                 '**********************************************************
                 VMesBoleta = Val(Mid(D1!FechaBoleta, 5, 2))
                 If IFecha = 1 Then
                    '----- Período Actual
                    VSaldoInicial = 0
                 Else
                    '----- Período Anterior
                    VSaldoInicial = Val(Format(VPrestamo + VComision - VPagos - VBonificaciones - VAdjudicacion, "000000000000000.00"))
                    VPrestamo = 0
                    VComision = 0
                    VPagos = 0
                    VBonificaciones = 0
                    VAdjudicacion = 0
                    '----- T R A D I C I O N A L
                    If D1!TipoPrestamo = "TR" Then
                       '----- Obtengo Refrendos
                       Set D3 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEMovimientosCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 3 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "Folio = " & D1!Folio & " AND " & _
                                  "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                   "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
                       D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D3, "") = False Then
                          VComision = IIf(IsNull(D3!SumaImporte), 0, Val(Format(D3!SumaImporte, "000000000000.00")))
                          VPagos = IIf(IsNull(D3!SumaImporte), 0, Val(Format(D3!SumaImporte, "000000000000.00")))
                       Else
                          VComision = 0
                          VPagos = 0
                       End If
                       '----- Obtengo Liquidaciones
                       VVPagos = 0: VVBonificaciones = 0
                       DameLiquidacionTradicional Fecha(0).Text, Fecha(1).Text, D1!Folio, D1!Estatus
                       VPagos = VPagos + VVPagos
                       VBonificaciones = VBonificaciones + VVBonificaciones
                    End If
                    '----- P A G O S
                    If D1!TipoPrestamo = "PF" Then
                       '----- Inicializo Valores
                       VVPagos = 0: VVBonificaciones = 0
                       DamePagos Fecha(0).Text, Fecha(1).Text, D1!Folio, VPrestamo, VComision
                       VPagos = VPagos + VVPagos
                       VBonificaciones = VBonificaciones + VVBonificaciones
                    End If
                    '----- A D J U D I C A C I O N E S
                    VVAdjudicacion = 0
                    DameAdjudicadas Fecha(0).Text, Fecha(1).Text, D1!Folio, D1!Estatus, D1!TipoPrestamo, VPrestamo, VComision, D1!FechaEnajenacion
                    VAdjudicacion = VVAdjudicacion
                 End If
                 '****************************************************************************************
                 '*      I N S E R T O    D A T O    E N    B U F F E R    D E    I M P R E S I O N      *
                 '****************************************************************************************
                 If VSaldoInicial <> 0 Or VPrestamo <> 0 Or VComision <> 0 Then
                    '----- Calculo Saldo Final
                    VSaldoFinal = Val(Format(VSaldoInicial + VPrestamo + VComision - VPagos - VBonificaciones - VAdjudicacion, "00000000000000.00"))
                    '----- Innserto Datos en Buffer de Impresión
                    Sql = "INSERT INTO SaldosBoletasBUFFER(Folio, SaldoInicial, Prestamo, Comision, Pagos, Bonificaciones, Adjudicacion, SaldoFinal, TipoPrestamo, Estatus, Mes, Anio, DMes, VAjusteFinalPAGOSPc) " & _
                          "VALUES(" & D1!Folio & ", " & VSaldoInicial & ", " & VPrestamo & ", " & VComision & ", " & VPagos & ", " & VBonificaciones & ", " & VAdjudicacion & ", " & VSaldoFinal & ", '" & _
                          D1!TipoPrestamo & "', '" & D1!Estatus & "', " & VMesBoleta & ", " & Format(Mid(D1!FechaBoleta, 1, 4), "0000") & ", '" & Meses(VMesBoleta) & "', " & VAjusteFinalPAGOSPc & ")"
                    SBUFFER.Execute (Sql)
                 End If
                 '----- Siguiente Registro
                 D1.MoveNext
           Wend
        End If
    Next IFecha
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SaldosBoletasBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte Saldos de Boletas
    Screen.MousePointer = 0
    SCRParametro = "": SCROrden = 0
    VCRParametros = 8
    VCRReporte = "Sicae0208020114.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "SALDOS DE BOLETAS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: SALDOS DE BOLETAS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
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
Private Sub DamePagos(FI As String, FF As String, Fol As Long, VP As Double, VC As Double)
    '***********************
    '*      P A G O S      *
    '***********************
    Set D2 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, " & _
                    "SICAEBoletas.NoCategoria, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, " & _
                    "SICAEMovimientosCaja.Importe, SICAEPagosFijos.PAlmacenaje, SICAEMovimientosCaja.IvaIC, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                    "SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.FechaMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.Folio = " & Fol & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, " & _
                    "SICAEBoletas.NoCategoria, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, " & _
                    "SICAEMovimientosCaja.Importe, SICAEPagosFijos.PAlmacenaje, SICAEMovimientosCaja.IvaIC, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, " & _
                    "SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.FechaMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.Folio = " & Fol & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    End If
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       '----- Recorro todos los registros seleccionados
       While Not D2.EOF
             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
             If D2!EstatusBoleta = "FC" And D2!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuperado
                VCapitalRecuperado = D2!Capital
                VInteresCobrado = D2!InteresCapitalizado
                '----- Acumulo Valores Finales
                Select Case D2!EstatusPagoFijo
                       Case Is = "PT"
                            '----- Calculo Ajuste de Pago Total
                            VAjusteFinalPAGOS = D2!Importe - (VCapitalRecuperado + VInteresCobrado)
                            '----- Calculo Pagos
                            VVPagos = VVPagos + VCapitalRecuperado + VInteresCobrado + VAjusteFinalPAGOS
                       Case Is = "PC"
                            '----- Calculo Ajuste de Pago de Capital
                            VAjusteFinalPAGOSPc = VAjusteFinalPAGOSPc + (D2!Importe - VCapitalRecuperado)
                            '----- Verifico si es una Liquidación Anticipada
                            If D2!EstatusBoleta = "FA" Then
                               '------ Valid si hay Penalización por Liquidación Anticipada
                               If ExistePenalizacionLiquidacion(NoSucursalGLOBAL, D1!Folio) = "S" Then
                                  VPagos = VPagos + VCapitalRecuperado + D2!PAlmacenaje
                                  VBonificaciones = VBonificaciones + (VInteresCobrado - D2!PAlmacenaje)
                               Else
                                  VPagos = VPagos + VCapitalRecuperado
                                  VBonificaciones = VBonificaciones + VInteresCobrado
                               End If
                            Else
                               VPagos = VPagos + VCapitalRecuperado
                               VBonificaciones = VBonificaciones + VInteresCobrado
                            End If
                       Case Is = "LV"
                            '----- Liquidación Virtual
                            VVPagos = VVPagos + VCapitalRecuperado + VInteresCobrado
                       Case Is = "AC"
                            '----- Liquidación por Abono a Capital
                            VVPagos = VVPagos + VCapitalRecuperado + VInteresCobrado
                End Select
             End If
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
    '----- Agrego Bonificacion de Comisiones de CAMBIATE A TRADICIONAL
    Set D2 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.FechaMovimiento, SICAEPagosFijos.Capital, " & _
          "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
          "SICAEPagosFijos.PIvaInteres, SICAEPagosFijos.Estatus, SICAEPagosFijos.Interes, SICAEBoletas.Estatus " & _
          "FROM (SICAEMovimientosCaja INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago AND " & _
                                                "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                "SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal) " & _
                                     "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.Folio = SICAEBoletas.Folio AND " & _
                                                "SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.Folio = " & Fol & " AND " & _
               "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                "SICAEPagosFijos.Estatus = 'PC' AND " & _
                "SICAEBoletas.Estatus = 'FC'"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       While Not D2.EOF
             '----- Acumulo Bonificación
             VVBonificaciones = VVBonificaciones + IIf(IsNull(D2!PAlmacenaje), 0, D2!PAlmacenaje) + _
                                                   IIf(IsNull(D2!PAdministracion), 0, D2!PAdministracion) + _
                                                   IIf(IsNull(D2!PCustodia), 0, D2!PCustodia) + _
                                                   IIf(IsNull(D2!PInteresDividido), 0, D2!PInteresDividido) + _
                                                   IIf(IsNull(D2!PIvaInteres), 0, D2!PIvaInteres)
             VVPagos = VVPagos + IIf(IsNull(D2!Capital), 0, D2!Capital)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub DameLiquidacionTradicional(FI As String, FF As String, Fol As Long, Est As String)
    '***********************************************************************
    '*      B O L E T A    T R A D I C I O N A L    L I Q U I D A D A      *
    '***********************************************************************
    Set D2 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagado - RecargosNormal) AS SumaPago, Sum(Importe) AS SumaImporte " & _
          "FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento IN (4,5,6) AND " & _
                "Folio = " & Fol & " AND " & _
               "(FechaMovimiento >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                "Estatus = 'A'"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       If Est = "LI" Then
          '----- Para LIQUIDACION NORMAL
          If D2!SumaPago > D2!SumaImporte Then
             VVPagos = VVPagos + IIf(IsNull(D2!SumaImporte), 0, Val(Format(D2!SumaImporte, "00000000000000.00")))
          Else
             VVPagos = VVPagos + IIf(IsNull(D2!SumaPago), 0, Val(Format(D2!SumaPago, "00000000000000.00")))
          End If
       Else
          '----- Para ABONO A CAPITAL O CAMBIATE A PAGOS
          VVPagos = VVPagos + IIf(IsNull(D2!SumaImporte), 0, Val(Format(D2!SumaImporte, "00000000000000.00")))
       End If
    End If
    '----- Obtengo Bonificaciones
    If Est = "LI" Then
       VVBonificaciones = DameBonificacionesTradicionalTOTAL(NoSucursalGLOBAL, D1!Folio, "TR", "'GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION', " & _
                                                                                               "'GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL', " & _
                                                                                               "'GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS', " & _
                                                                                               "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR LIQUIDACION', " & _
                                                                                               "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR ABONO CAPITAL', " & _
                                                                                               "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR CAMBIO PAGOS'", FI, FF)
    End If
End Sub
Private Sub DameAdjudicadas(FI As String, FF As String, Fol As Long, Est As String, TP As String, VP As Double, VC As Double, VFA As String)
   '************************************************
   '*      B O L E T A    A D J U D I C A D A      *
   '************************************************
   If Est = "EN" Then
      '***********************************
      '*      T R A D I C I O N A L      *
      '***********************************
      If TP = "TR" Then
         '----- Obtengo Adjudicacion
         If Val(VFA) >= Val(Format(FI, "yyyymmdd")) And Val(VFA) <= Val(Format(FF, "yyyymmdd")) Then
            VVAdjudicacion = VP + VC
         End If
      End If
      '***********************
      '*      P A G O S      *
      '***********************
      If TP = "PF" Then
         '----- Obtengo Adjudicaciones PAGADAS
         Set D2 = New ADODB.Recordset
         Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                      "SICAEMovimientosCaja.FechaMovimiento " & _
               "FROM SICAEBoletas " & _
               "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                          "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
               "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                     "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                     "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                     "SICAEBoletas.Estatus = 'EN' AND " & _
                     "SICAEBoletas.Folio = " & D1!Folio & " AND " & _
                    "(SICAEBoletas.FechaEnajenacion >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                     "SICAEBoletas.FechaEnajenacion <= '" & Format(FF, "yyyymmdd") & "')"
         D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
         If Datavacio(D2, "") = False Then
            VAdjudicacionPAGADA = 0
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
                  VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
                  '----- Siguiente Registro
                  D2.MoveNext
            Wend
         End If
         '----- Obtengo Adjudicaciones TOTALES
         Set D2 = New ADODB.Recordset
         Sql = "SELECT Sum(Prestamo + Interes) AS SumaTotal FROM SICAEBoletas " & _
               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                     "TipoPrestamo = 'PF' AND " & _
                    "(FechaEnajenacion >= '" & Format(FI, "yyyymmdd") & "' AND " & _
                     "FechaEnajenacion <= '" & Format(FF, "yyyymmdd") & "') AND " & _
                     "Estatus = 'EN' AND " & _
                     "Folio = " & Fol
         D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
         If Datavacio(D2, "") = False Then
            VVAdjudicacion = IIf(IsNull(D2!SumaTotal), 0, Val(Format(D2!SumaTotal, "000000000000.00"))) - VAdjudicacionPAGADA
         End If
      End If
   Else
      VVAdjudicacion = 0
   End If
End Sub
