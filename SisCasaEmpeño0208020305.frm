VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaLiquidaciones 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Liquidaciones"
   ClientHeight    =   2160
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7485
   Icon            =   "SisCasaEmpeño0208020305.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   7485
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
         Picture         =   "SisCasaEmpeño0208020305.frx":030A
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
         Picture         =   "SisCasaEmpeño0208020305.frx":0614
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
      Width           =   7485
      _ExtentX        =   13203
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
            Picture         =   "SisCasaEmpeño0208020305.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020305.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaLiquidaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaLiquidaciones
'   ARCHIVO     : SisCasaEmpeño0208020305.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: LIQUIDACIONES
'   FECHA INICIO: 02-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDescripcion As String
Dim VCliente As String
Dim VTipoCliente As String
Dim VUsuario As String
Dim VFecha As String
Dim VFechaMovimiento As String
Dim SwPrestamo As Boolean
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
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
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
    CatFechas(0).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    '******************************************************
    '*                                                    *
    '*    AGREGO AL REPORTE LA LIQUIDACIONES DE PAGOS     *
    '*                                                    *
    '******************************************************
    Set D0 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Liquidados de PAGOS
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Estatus AS EstatusBoleta, " & _
             "SICAEPagosFijos.NoPago, SICAEMovimientosCaja.FechaMovimiento AS FechaPago, SICAEMovimientosCaja.Estatus AS EstatusPago, " & _
             "SICAEMovimientosCaja.NoUsuario AS UsuarioPago, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.FechaMovimiento " & _
             "FROM (SICAEBoletas " & _
             "INNER JOIN SICAEPagosFijos ON SICAEBoletas.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEBoletas.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEBoletas.Pagos = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                                "SICAEPagosFijos.Folio = SICAEMovimientosCaja.Folio AND " & _
                                                "SICAEPagosFijos.NoPago = SICAEMovimientosCaja.NoPago " & _
             "WHERE SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento <> 0 AND " & _
                   "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                   "SICAEBoletas.Estatus IN ('FI', 'FA', 'FR', 'FC') AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
             "ORDER BY SICAEBoletas.Folio"
    Else
       Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Estatus AS EstatusBoleta, " & _
             "SICAEPagosFijos.NoPago, SICAEMovimientosCaja.FechaMovimiento AS FechaPago, SICAEMovimientosCaja.Estatus AS EstatusPago, " & _
             "SICAEMovimientosCaja.NoUsuario AS UsuarioPago, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.FechaMovimiento " & _
             "FROM SICAEBoletas " & _
             "INNER JOIN SICAEPagosFijos ON SICAEBoletas.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEBoletas.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEBoletas.Pagos = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                                "SICAEPagosFijos.Folio = SICAEMovimientosCaja.Folio AND " & _
                                                "SICAEPagosFijos.NoPago = SICAEMovimientosCaja.NoPago " & _
             "WHERE SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento <> 0 AND " & _
                   "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                   "SICAEBoletas.Estatus IN ('FI', 'FA', 'FR', 'FC') AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
             "ORDER BY SICAEBoletas.Folio"
    End If
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "LIQUIDACIONES PAGOS    ", Avance, Contador / Registros, True
             '---- Guardo Valores
             VFechaMovimiento = Format(Mid(D0!FechaMovimiento, 7, 2) + "/" + Mid(D0!FechaMovimiento, 5, 2) + "/" + Mid(D0!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
             '----- Obtengo Datos de Boleta Liquidada
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & D0!NoSucursal & " AND " & _
                                                    "Folio = " & D0!Folio
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                '----- Obtengo Descripciones
                VUsuario = DameUsuario(D0!UsuarioPago)
                VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
                VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
                '----- Obtengo Factores
                If D1!NoCategoria = 1 Or D1!NoCategoria = 2 Or D1!NoCategoria = 3 Then
                   '*****************************
                   '*                           *
                   '*     Categorías de Oro     *
                   '*                           *
                   '*****************************
                   '----- Valido Descripciones Vacias
                   If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                   SwPrestamo = False
                   '----- Verifico 8 Kilates
                   If D1!Valor01 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 Kilates
                   If D1!Valor02 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 14 Kilates
                   If D1!Valor03 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 18 Kilates
                   If D1!Valor04 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 21 Kilates
                   If D1!Valor05 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico ORO FINO
                   If D1!Valor06 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico MEDALLA
                   If D1!Valor07 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor07 & ", " & D1!Costo07 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2 PESOS ORO
                   If D1!Valor08 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '2 PESOS ORO', 8, '2 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor08 * 1.7 & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2.5 PESOS ORO
                   If D1!Valor09 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '2.5 PESOS ORO', 9, '2.5 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor09 * 2.1 & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 5 PESOS ORO
                   If D1!Valor10 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '5 PESOS ORO', 10, '5 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor10 * 4.1 & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 PESOS ORO
                   If D1!Valor11 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '10 PESOS ORO', 11, '10 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor11 * 8.3 & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 20 PESOS ORO
                   If D1!Valor12 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '20 PESOS ORO', 12, '20 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor12 * 16.6 & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 50 PESOS ORO
                   If D1!Valor13 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '50 PESOS ORO', 13, '50 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor13 * 41.6 & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                Else
                   '*******************************
                   '*                             *
                   '*     Resto de Categorías     *
                   '*                             *
                   '*******************************
                   '----- Obtengo Descripción
                   VDescripcion = DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio)
                   '----- Inserto Datos en Buffer
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                         "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & VDescripcion & "', 0, ' ', " & D1!Prestamo & ", " & _
                         D1!Prestamo & ", " & D1!Interes & ", 0, 0, " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                   SBUFFER.Execute (Sql)
                End If
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Avance.Cls
    '************************************************************
    '*                                                          *
    '*    AGREGO AL REPORTE LA LIQUIDACIONES DE TRADICIONAL     *
    '*                                                          *
    '************************************************************
    Set D0 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Liquidados de TRADICIONAL
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.FechaBoleta, " & _
          "SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.FechaMovimiento AS FechaPago, " & _
          "SICAEMovimientosCaja.NoUsuario AS UsuarioPago, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEBoletas " & _
          "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                             "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
          "GROUP BY SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.FechaBoleta, SICAEMovimientosCaja.TipoMovimiento, " & _
                   "SICAEBoletas.Estatus, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                   "SICAEMovimientosCaja.Estatus " & _
          "HAVING SICAEMovimientosCaja.Estatus = 'A' AND " & _
                 "SICAEMovimientosCaja.TipoMovimiento IN (4, 5, 6) AND " & _
                 "SICAEBoletas.Estatus IN ('LI', 'AC', 'CF') AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
          "ORDER BY SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "LIQUIDACIONES TRADICIONAL    ", Avance, Contador / Registros, True
             '---- Guardo Valores
             VFechaMovimiento = Format(Mid(D0!FechaMovimiento, 7, 2) + "/" + Mid(D0!FechaMovimiento, 5, 2) + "/" + Mid(D0!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
             '----- Obtengo Datos de Boleta Liquidada
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & D0!NoSucursal & " AND " & _
                                                    "Folio = " & D0!Folio
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                '----- Obtengo Descripciones
                VUsuario = DameUsuario(D0!UsuarioPago)
                VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
                VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
                '----- Obtengo Factores
                If D1!NoCategoria = 1 Or D1!NoCategoria = 2 Or D1!NoCategoria = 3 Then
                   '*****************************
                   '*                           *
                   '*     Categorías de Oro     *
                   '*                           *
                   '*****************************
                   If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                   SwPrestamo = False
                   '----- Verifico 8 Kilates
                   If D1!Valor01 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 Kilates
                   If D1!Valor02 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 14 Kilates
                   If D1!Valor03 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 18 Kilates
                   If D1!Valor04 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 21 Kilates
                   If D1!Valor05 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico ORO FINO
                   If D1!Valor06 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico MEDALLA
                   If D1!Valor07 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor07 & ", " & D1!Costo07 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2 PESOS ORO
                   If D1!Valor08 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '2 PESOS ORO', 8, '2 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor08 * 1.7 & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2.5 PESOS ORO
                   If D1!Valor09 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '2.5 PESOS ORO', 9, '2.5 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor09 * 2.1 & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 5 PESOS ORO
                   If D1!Valor10 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '5 PESOS ORO', 10, '5 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor10 * 4.1 & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 PESOS ORO
                   If D1!Valor11 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '10 PESOS ORO', 11, '10 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor11 * 8.3 & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 20 PESOS ORO
                   If D1!Valor12 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '20 PESOS ORO', 12, '20 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor12 * 16.6 & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 50 PESOS ORO
                   If D1!Valor13 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                            "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '50 PESOS ORO', 13, '50 PESOS ORO', " & D1!Prestamo & ", " & _
                            IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor13 * 41.6 & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                Else
                   '*******************************
                   '*                             *
                   '*     Resto de Categorías     *
                   '*                             *
                   '*******************************
                   '----- Obtengo Descripción
                   VDescripcion = DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio)
                   '----- Inserto Datos en Buffer
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Estatus, Folio, FechaOrden, Fecha, Descripcion07, Cliente, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, NombreUsuario, Motivo) " & _
                         "VALUES('" & D1!TipoPrestamo & "', " & D1!Folio & ", '" & D1!FechaBoleta & "', '" & VFecha & "', '" & D0!EstatusBoleta & "', '" & VCliente & "', '" & VDescripcion & "', 0, ' ', " & D1!Prestamo & ", " & _
                         D1!Prestamo & ", " & D1!Interes & ", 0, 0, " & D1!PInteres & ", '" & VUsuario & "', '" & VFechaMovimiento & "')"
                   SBUFFER.Execute (Sql)
                End If
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Boletas Liquidadas
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 8
       VCRReporte = "Sicae0208020305.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "LIQUIDACIONES"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: LIQUIDACIONES"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(0).Enabled = True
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

