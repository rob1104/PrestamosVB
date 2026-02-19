VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosResumenMovimientos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Resumen de Movimiento por Caja"
   ClientHeight    =   2205
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9525
   Icon            =   "SisCasaEmpeño0208020109.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2205
   ScaleWidth      =   9525
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   5
      Top             =   900
      Width           =   9435
      Begin VB.ComboBox Caja 
         Height          =   315
         Left            =   4080
         TabIndex        =   2
         Top             =   300
         Width           =   2595
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3000
         Picture         =   "SisCasaEmpeño0208020109.frx":030A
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
         Left            =   1740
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
         Caption         =   "Caja:"
         Height          =   195
         Left            =   3540
         TabIndex        =   7
         Top             =   360
         Width           =   1635
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Movimientos:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   6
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
      ScaleWidth      =   9375
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1800
      Width           =   9435
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9525
      _ExtentX        =   16801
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
            ImageIndex      =   12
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
      Left            =   120
      Top             =   2520
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":3098
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020109.frx":33B2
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
Attribute VB_Name = "MBReportesDiariosResumenMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosResumenMovimientos
'   ARCHIVO     : SisCasaEmpeño0208020109.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: RESUMEN DE MOVIMIENTOS POR CAJA
'   FECHA INICIO: 01-MAY-2011
'   FECHA U.MOD.: 27-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VAjusteFinal As Double
Dim VCapitalRecuperado As Double
Dim VInteresCobrado As Double
Private Sub Caja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Cargo Cajas
    CargoCajas
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    CatFechas(0).Enabled = False
    Caja.Enabled = False
    Fecha(0).BackColor = WHITE
    DoEvents
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosCajaBUFFER")
    '********************************************
    '*                                          *
    '*     P R E S T A M O S    N U E V O S     *
    '*                                          *
    '********************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                 "SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.Caja, " & _
                 "SICAEMovimientosCaja.HoraMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text) & " AND " & _
                "SICAEBoletas.Estatus <> 'CA' AND " & _
                "SICAEBoletas.Estatus <> 'CN' AND " & _
                "SICAEBoletas.Estatus <> 'CI'"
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
             UpdateStatus NARANJA, "PRESTAMOS NUEVOS  ", Avance, Contador / Registros, True
             '----- Inserto Préstamos Nuevos
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(1, 'PRESTAMOS NUEVOS', '" & D1!HoraMovimiento & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************************************************************************************
    '*                                                                                            *
    '*     S A L I D A S    D E    I N V E N T A R I O    D E    B I L L E T E / M O N E D A      *
    '*                                                                                            *
    '**********************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Tipo = 'SALIDA' AND " & _
                                                              "Fecha = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                              "NoCaja = " & DameNumeroCaja(Caja.Text) & " AND " & _
                                                             "(Proviene = 'SALIDA DE INVENTARIO BILLETES/MONEDA' OR " & _
                                                              "Proviene LIKE '" & CaracterBUSQUEDA & "CANCELACION DE" & CaracterBUSQUEDA & "')"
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
             UpdateStatus NARANJA, "SALIDAS DE INVENTARIO DE BILLETE/MONEDA    ", Avance, Contador / Registros, True
             '----- Inserto Salidas de Caja
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(2, 'SALIDAS DE INVENTARIO DE BILLETE/MONEDA', '" & D1!Hora & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', '" & D1!Proviene & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************************************
    '*                                            *
    '*     N O T A S    D E    C R E D I T O      *
    '*                                            *
    '**********************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaNota = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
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
             UpdateStatus NARANJA, "SALIDAS DE CAJA  ", Avance, Contador / Registros, True
             '----- Inserto Salidas de Caja
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(3, 'NOTAS DE CREDITO', '" & D1!HoraNota & "', " & D1!FolioBoleta & ", " & D1!Cantidad & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', '" & D1!Autorizo & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************************************************
    '*                                                                       *
    '*     D E P O S I T O   D E   V O U C H E R S   D E   J O Y E R I A     *
    '*                                                                       *
    '*************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS VENTAS DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(4, 'DEPOSITO VOUCHERS VENTAS DE JOYERIA', '" & D1!HoraMovimiento & "', " & D1!FolioRemision & ", " & D1!TotalPagar & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************************************************************************************************************
    '*                                                                                                                    *
    '*     D E P O S I T O   D E   V O U C H E R S   D  E   S E P A R A D O S   Y   P A G O S   D E    J O Y E R I A      *
    '*                                                                                                                    *
    '**********************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, " & _
                 "SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.HoraPago, " & _
                 "SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.NoUsuario, SICAEVentasJoyeriaPagos.Estatus, " & _
                 "SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, " & _
                 "SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS SEPARADO Y PAGOS DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(5, 'DEPOSTIO VOUCHERS SEPARADO Y PAGOS DE JOYERIA', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '****************************************************************************************************************************************
    '*                                                                                                                                      *
    '*     D E P O S I T O   D E   V O U C H E R S   D  E   L I Q U I D A C I O N E S   D E   S E P A R A D O S   D E    J O Y E R I A      *
    '*                                                                                                                                      *
    '****************************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, " & _
                 "SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, " & _
                 "SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, " & _
                 "SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.Caja, " & _
                 "SICAEVentasJoyeriaGeneral.FolioNota, SICAEVentasJoyeriaPagos.HoraPago, SICAEVentasJoyeriaPagos.NoUsuario " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS LIQUIDADCION DE SEPARADO DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(6, 'DEPOSITO VOUCHERS LIQUIDACION DE SEPARADO DE JOYERIA', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************************************************************************
    '*                                                                                 *
    '*     D E P O S I T O   D E   V O U C H E R S   D E   E L E C T R O N I C O S     *
    '*                                                                                 *
    '***********************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS VENTAS DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(7, 'DEPOSITO VOUCHERS VENTAS DE ELECTRONICOS', '" & D1!HoraMovimiento & "', " & D1!FolioRemision & ", " & D1!TotalPagar & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '********************************************************************************************************************************
    '*                                                                                                                              *
    '*     D E P O S I T O   D E   V O U C H E R S   D  E   S E P A R A D O S   Y   P A G O S   D E    E L E C T R O N I C O S      *
    '*                                                                                                                              *
    '********************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, " & _
                 "SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.HoraPago, " & _
                 "SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.NoUsuario, SICAEVentasElectronicosPagos.Estatus, " & _
                 "SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, " & _
                 "SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS SEPARADO Y PAGOS DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(8, 'DEPOSTIO VOUCHERS SEPARADO Y PAGOS DE ELECTRONICOS', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**************************************************************************************************************************************************
    '*                                                                                                                                                *
    '*     D E P O S I T O   D E   V O U C H E R S   D  E   L I Q U I D A C I O N E S   D E   S E P A R A D O S   D E    E L E C T R O N I C O S      *
    '*                                                                                                                                                *
    '**************************************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, " & _
                 "SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, " & _
                 "SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, " & _
                 "SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, " & _
                 "SICAEVentasElectronicosGeneral.FolioNota, SICAEVentasElectronicosPagos.HoraPago, SICAEVentasElectronicosPagos.NoUsuario " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "DEPOSITO VOUCHERS LIQUIDADCION DE SEPARADO DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(9, 'DEPOSITO VOUCHERS LIQUIDACION DE SEPARADO DE ELECTRONICOS', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************
    '*                    *
    '*     P A G O S      *
    '*                    *
    '**********************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo  " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text) & " AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text) & " AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VAjusteFinal = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS  ", Avance, Contador / Registros, True
             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                VCapitalRecuperado = 0: VInteresCobrado = 0
                If D1!EstatusPagoFijo = "PT" Then
                   VCapitalRecuperado = D1!Capital
                   VInteresCobrado = D1!InteresCapitalizado
                Else
                   VCapitalRecuperado = D1!Capital
                End If
                '----- Calculo Ajuste Final
                VAjusteFinal = D1!Importe - (VCapitalRecuperado + VInteresCobrado)
                '----- Inserto Pagos
                Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                      "VALUES(10, 'PAGOS', '" & D1!HoraMovimiento & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       If VAjusteFinal <> 0 Then
          '----- Inserto Pagos
          Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                "VALUES(10, 'PAGOS', '99:99:99', 999999, " & VAjusteFinal & ", 'AJUSTE FINAL', 'PF', ' ')"
          SBUFFER.Execute (Sql)
       End If
    End If
    '************************************************************************************************************************
    '*                                                                                                                      *
    '*     C O M I S I O N E S   P O R   L I Q U I D A C I O N E S   D E   P A G O S   C O M O   T R A D I C I O N A L      *
    '*                                                                                                                      *
    '************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria , SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento, SICAEPagosAcumulados.Caja " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago = 25 AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PENALIZACIONES POR LIQUIDACIONES TOTALES  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(11, 'PENALIZACIONES POR LIQUIDACIONES TOTALES', '" & D1!HoraMovimiento & "', " & D1!FolioBoleta & ", " & D1!ImportePagado & ", '" & DameUsuario(D1!NoUsuario) & "', 'PF', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '************************************************************************************************************************
    '*                                                                                                                      *
    '*     C O M I S I O N E S   P R O P O R C I O N A L E S   P O R   R E S S T R U C T U R A   D E   P R E S T M A O      *
    '*                                                                                                                      *
    '************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria, SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento, SICAEPagosAcumulados.Caja " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago = 2 AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS POR REESTRUCUTRA DE PRESTAMO  ", Avance, Contador / Registros, True
             '----- Inserto Comisiones por Reestructura de Prestamo
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(12, 'PAGOS POR REESTRUCTURA DE PRESTAMO', '" & D1!HoraMovimiento & "', " & D1!FolioBoleta & ", " & D1!ImportePagado & ", '" & DameUsuario(D1!NoUsuario) & "', 'PF', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '********************************************************************************************************************
    '*                                                                                                                  *
    '*     C O M I S I O N E S   P R O P O R C I O N A L E S   P O R   C A M B I O   D E   P L A N   D E   P A G O      *
    '*                                                                                                                  *
    '********************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCanceladasVirtual.NoSucursal, SICAEBoletasCanceladasVirtual.FolioCancelada, SICAEBoletasCanceladasVirtual.FechaCancelada, " & _
                 "SICAEBoletasCanceladasVirtual.HoraCancelada, SICAEBoletasCanceladasVirtual.FolioOriginal, SICAEBoletasCanceladasVirtual.FolioNuevo, " & _
                 "SICAEBoletasCanceladasVirtual.Prestamo, SICAEBoletasCanceladasVirtual.ComisionOriginal, SICAEBoletasCanceladasVirtual.ValorProporcional, " & _
                 "SICAEBoletasCanceladasVirtual.ComisionReal, SICAEBoletasCanceladasVirtual.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                 "SICAEBoletasCanceladasVirtual.Estatus, SICAEBoletasCanceladasVirtual.Caja " & _
          "FROM SICAEBoletasCanceladasVirtual " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                "SICAEBoletasCanceladasVirtual.FechaCancelada = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCanceladasVirtual.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS POR CAMBIO PLAN DE PAGO  ", Avance, Contador / Registros, True
             '----- Inserto Comisiones por Reestructura de Prestamo
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(13, 'PAGOS POR CAMBIO DE PLAN DE PAGO', '" & D1!HoraCancelada & "', " & D1!FolioCancelada & ", " & D1!ValorProporcional & ", '" & DameUsuario(D1!NoUsuario) & "', 'PF', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '******************************************************************************************************************************
    '*                                                                                                                            *
    '*     C O M I S I O N E S   P R O P O R C I O N A L E S   P O R   C A M B I A T E   A   P L A N   T R A D I C I O N A L      *
    '*                                                                                                                            *
    '******************************************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCambiateTradicional.NoSucursal, SICAEBoletasCambiateTradicional.FolioCambiate, SICAEBoletasCambiateTradicional.FechaCambiate, " & _
                 "SICAEBoletasCambiateTradicional.HoraCambiate, SICAEBoletasCambiateTradicional.FolioBoleta, SICAEBoletasCambiateTradicional.PrestamoOriginal, " & _
                 "SICAEBoletasCambiateTradicional.ComisionOriginal, SICAEBoletasCambiateTradicional.PrestamoNuevo, SICAEBoletasCambiateTradicional.ComisionProporcional, " & _
                 "SICAEBoletasCambiateTradicional.ComisionReal, SICAEBoletasCambiateTradicional.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                 "SICAEBoletasCambiateTradicional.Estatus, SICAEBoletasCambiateTradicional.HoraCambiate, SICAEBoletasCambiateTradicional.Caja " & _
          "FROM SICAEBoletasCambiateTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                "SICAEBoletasCambiateTradicional.FechaCambiate = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCambiateTradicional.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS POR CAMBIATE A TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Inserto Comisiones por Reestructura de Prestamo
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(14, 'PAGOS POR CAMBIATE A TRADICIONAL', '" & D1!HoraCambiate & "', " & D1!FolioBoleta & ", " & D1!ComisionProporcional & ", '" & DameUsuario(D1!NoUsuario) & "', 'PF', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*******************************************************************
    '*                                                                 *
    '*     L I Q U I D A C I O N E S    T R A D I C I O N A L E S      *
    '*                                                                 *
    '*******************************************************************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                    "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text)
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                    "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text)
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(15, 'LIQUIDACIONES TRADICIONAL', '" & D1!HoraMovimiento & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '************************************************************
    '*                                                          *
    '*     R E F R E N D O S     T R A D I C I O N A L E S      *
    '*                                                          *
    '************************************************************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                    "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text)
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                    "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.Caja = " & DameNumeroCaja(Caja.Text)
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(16, 'REFRENDOS TRADICIONAL', '" & D1!HoraMovimiento & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '****************************
    '*                          *
    '*     R E C A R G O S      *
    '*                          *
    '****************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria, SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento, SICAEPagosAcumulados.Caja " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago IN (1,4,6,11,12,13,14) AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "RECARGOS  ", Avance, Contador / Registros, True
             '----- Inserto Comisiones por Reestructura de Prestamo
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(17, 'RECARGOS', '" & D1!HoraMovimiento & "', " & D1!FolioBoleta & ", " & D1!ImportePagado & ", '" & DameUsuario(D1!NoUsuario) & "', 'PF', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***************************************************
    '*                                                 *
    '*     B O L E T A S    R E C U P E R A D A S      *
    '*                                                 *
    '***************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasRecuperadas.*, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria " & _
          "FROM SICAEBoletasRecuperadas " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasRecuperadas.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasRecuperadas.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasRecuperadas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasRecuperadas.Estatus = 'A' AND " & _
                "SICAEBoletasRecuperadas.FechaRecuperacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasRecuperadas.Caja = " & DameNumeroCaja(Caja.Text)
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
             UpdateStatus NARANJA, "PAGOS POR RECUPERACION DE BOLETAS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(18, 'PAGOS POR BOLETAS RECUPERADAS', '" & D1!HoraRecuperacion & "', " & D1!FolioBoleta & ", " & _
                   D1!Capital + D1!SubTotalComision + D1!Recargos + D1!Penalizacion - D1!IvaComision & ", '" & _
                   DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************************
    '*                                               *
    '*     P A G O S    D E    S E R V I C I O S     *
    '*                                               *
    '*************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosServicios " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Estatus = 'A' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS DE SERVICIOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(19, 'PAGOS DE SERVICIOS', '" & D1!HoraPago & "', " & D1!NoPago & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', '" & Mid(Trim(D1!Referencia) + " " + Trim(D1!Autorizacion), 1, 60) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***************************
    '*                         *
    '*     A B O N I T O S     *
    '*                         *
    '***************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento, SICAEPagosAcumulados.Caja " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago = 20 AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ABONITOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(20, 'ABONITOS', '" & D1!HoraMovimiento & "', " & D1!FolioBoleta & ", " & D1!ImportePagado & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*****************************************************
    '*                                                   *
    '*     R E P O R T E S    D E    E X T R A V I O     *
    '*                                                   *
    '*****************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento, SICAEPagosAcumulados.Caja " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago IN (3,15) AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ABONITOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(21, 'REPORTES DE EXTRAVIO', '" & D1!HoraMovimiento & "', " & D1!FolioBoleta & ", " & D1!ImportePagado & ", '" & DameUsuario(D1!NoUsuario) & "', '" & D1!TipoPrestamo & "', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '************************************************
    '*                                              *
    '*     V E N T A S    D E    J O Y E R I A      *
    '*                                              *
    '************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTAS DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(22, 'VENTAS DE JOYERIA', '" & D1!HoraMovimiento & "', " & D1!FolioRemision & ", " & D1!TotalPagar & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*********************************************************************
    '*                                                                   *
    '*     S E P A R A D O S   Y   P A G O S   D E    J O Y E R I A      *
    '*                                                                   *
    '*********************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, " & _
                 "SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.HoraPago, " & _
                 "SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.NoUsuario, SICAEVentasJoyeriaPagos.Estatus, " & _
                 "SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, " & _
                 "SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "SEPARADO Y PAGOS DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(23, 'SEPARADO Y PAGOS DE JOYERIA', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***************************************************************************************
    '*                                                                                     *
    '*     L I Q U I D A C I O N E S   D E   S E P A R A D O S   D E    J O Y E R I A      *
    '*                                                                                     *
    '***************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, " & _
                 "SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, " & _
                 "SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, " & _
                 "SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.Caja, " & _
                 "SICAEVentasJoyeriaGeneral.FolioNota, SICAEVentasJoyeriaPagos.HoraPago, SICAEVentasJoyeriaPagos.NoUsuario " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "LIQUIDACION DE SEPARADO DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(24, 'LIQUIDACION DE SEPARADO DE JOYERIA', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************************************************
    '*                                                        *
    '*     V E N T A S    D E    E L E C T R O N I C O S      *
    '*                                                        *
    '**********************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTAS DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(25, 'VENTAS DE ELECTRONICOS', '" & D1!HoraMovimiento & "', " & D1!FolioRemision & ", " & D1!TotalPagar & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*******************************************************************************
    '*                                                                             *
    '*     S E P A R A D O S   Y   P A G O S   D E    E L E C T R O N I C O S      *
    '*                                                                             *
    '*******************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, " & _
                 "SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.HoraPago, " & _
                 "SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.NoUsuario, SICAEVentasElectronicosPagos.Estatus, " & _
                 "SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, " & _
                 "SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "SEPARADO Y PAGOS DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(26, 'SEPARADO Y PAGOS DE ELECTRONICOS', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************************************************************************
    '*                                                                                               *
    '*     L I Q U I D A C I O N E S   D E   S E P A R A D O S   D E    E L E C T R O N I C O S      *
    '*                                                                                               *
    '*************************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, " & _
                 "SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, " & _
                 "SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, " & _
                 "SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, " & _
                 "SICAEVentasElectronicosGeneral.FolioNota, SICAEVentasElectronicosPagos.HoraPago, SICAEVentasElectronicosPagos.NoUsuario " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.Caja = " & DameNumeroCaja(Caja.Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "LIQUIDACION DE SEPARADO DE ELECTRONICOS  ", Avance, Contador / Registros, True
             '----- Inserto Pagos Tradicionales
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(27, 'LIQUIDACION DE SEPARADO DE ELECTRONICOS', '" & D1!HoraPago & "', " & D1!FolioRemision & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '************************************
    '*                                  *
    '*     O R O    Y    P L A T A      *
    '*                                  *
    '************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEOroPlataGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus IN ('V', 'S') AND " & _
                "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Caja = " & DameNumeroCaja(Caja.Text)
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
             UpdateStatus NARANJA, "COMPRA DE ORO Y PLATA  ", Avance, Contador / Registros, True
             '----- Inserto Plazos
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(28, 'COMPRA DE ORO Y PLATA', '" & D1!HoraMovimiento & "', " & D1!Folio & ", " & D1!Total & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '**********************************************************************************************
    '*                                                                                            *
    '*     E N T R A D A S    A    I N V E N T A R I O    D E    B I L L E T E / M O N E D A      *
    '*                                                                                            *
    '**********************************************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Tipo = 'ENTRADA' AND " & _
                                                              "Fecha = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                              "NoCaja = " & DameNumeroCaja(Caja.Text) & " AND " & _
                                                             "(Proviene = 'ENTRADA A INVENTARIO BILLETES/MONEDA' OR " & _
                                                              "Proviene LIKE '" & CaracterBUSQUEDA & "CANCELACION DE" & CaracterBUSQUEDA & "')"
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
             UpdateStatus NARANJA, "ENTRADAS A INVENTARIO DE BILLETE/MONEDA    ", Avance, Contador / Registros, True
             '----- Inserto Salidas de Caja
             Sql = "INSERT INTO ReporteMovimientosCajaBUFFER(Tipo, Descripcion, Hora, Folio, Importe, Usuario, TipoPrestamo, Observacion) " & _
                   "VALUES(29, 'ENTRADAS A INVENTARIO DE BILLETE/MONEDA', '" & D1!Hora & "', " & D1!Folio & ", " & D1!Importe & ", '" & DameUsuario(D1!NoUsuario) & "', ' ', '" & D1!Proviene & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosCajaBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Resumen de Movimientos por Caja
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 9
       VCRReporte = "Sicae0208020109.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "RESUMEN DE MOVIMIENTOS POR CAJA"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaMovimiento": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "Caja": CRParametros(9) = Caja.Text
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: RESUMEN DE MOVIMIENTOS POR CAJA"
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
    CatFechas(0).Enabled = True
    Caja.Enabled = True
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
Private Sub CargoCajas()
    '----- Cargo Cajas
    Sql = "SELECT * FROM SICAECatalogoCajas ORDER BY NombreCaja"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Caja.Clear
       While Not D1.EOF
             '----- Agrego Caja
             Caja.AddItem Trim(D1!NombreCaja)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Caja.ListIndex = 0
    End If
End Sub


