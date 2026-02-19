VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaBoletasAdjudicadasHistorial 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Boletas Adjudicadas y Extemporáneas con Historial"
   ClientHeight    =   2925
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9900
   Icon            =   "SisCasaEmpeño0208020308.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2925
   ScaleWidth      =   9900
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   60
      TabIndex        =   8
      Top             =   900
      Width           =   9795
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   4680
         Picture         =   "SisCasaEmpeño0208020308.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   1020
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2220
         Picture         =   "SisCasaEmpeño0208020308.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   1020
         Width           =   315
      End
      Begin VB.ComboBox Usuario 
         Height          =   315
         Left            =   1020
         TabIndex        =   1
         Top             =   660
         Width           =   8595
      End
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   300
         Width           =   8595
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
         Left            =   1020
         TabIndex        =   2
         Top             =   1020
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
         Left            =   3480
         TabIndex        =   4
         Top             =   1020
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "A Fecha:"
         Height          =   195
         Left            =   2700
         TabIndex        =   12
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   1935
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
      ScaleWidth      =   9735
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   2520
      Width           =   9795
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9900
      _ExtentX        =   17463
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
      Left            =   180
      Top             =   3780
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
            Picture         =   "SisCasaEmpeño0208020308.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020308.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaBoletasAdjudicadasHistorial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************************************************
'
'   FORMA       : MBReportesAuditoriaBoletasAdjudicadasHistorial
'   ARCHIVO     : SisCasaEmpeño0208020304.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: BOLETAS ADJUDICADAS Y EXTEMPORANEAS CON HISTOTRIAL
'   FECHA INICIO: 21-ENE-2014
'   FECHA U.MOD.: 19-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*************************************************************************************************************
Option Explicit
Dim VDescripcion As String
Dim VCliente As String
Dim VTipoCliente As String
Dim VUsuario As String
Dim VFecha As String
Dim VFechaOrden As String
Dim SwPrestamo As Boolean
Dim VPrestamos As Long
Dim VAdjudicadas As Long
Dim VEstatus As String
Dim SWImprime As Boolean
Private Sub CategoriaPrestamo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub CategoriaPrestamo_KeyPress(KeyAscii As Integer)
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
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
    Fecha(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Inicializo Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Cargo Categorías Préstamos
    CargaCategoriasPrestamos
    '----- Cargo Usuarios
    CargoUsuarios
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
    CategoriaPrestamo.Enabled = False
    Usuario.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Determino Usuario
    Sql1 = ""
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Adjudicados
    '**************************************************************************************
    '*                                                                                    *
    '*      B O L E T A S    A D J U D I C A D A S    Y    E X T E M P O R A N E A S      *
    '*                                                                                    *
    '**************************************************************************************
    If Trim(CategoriaPrestamo.Text) = "TODAS" Then
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "(Estatus = 'EN' OR " & _
                                              "EstatusExtemporanea = 'LE') " & Sql1 & _
                                              "ORDER BY Folio"
    Else
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "NoCategoria = " & Val(Left(CategoriaPrestamo.Text, 3)) & " AND " & _
                                             "(Estatus = 'EN' OR " & _
                                              "EstatusExtemporanea = 'LE') " & Sql1 & _
                                              "ORDER BY Folio"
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
             UpdateStatus NARANJA, "BOLETAS ADJUDICADAS Y EXTEMPORANEAS CON HISTORIAL    ", Avance, Contador / Registros, True
             '----- Determino Fechas
             If D1!Estatus = "EN" Then
                '----- Valido Rango de Fechas de Adjudicación
                If D1!FechaEnajenacion >= Format(Fecha(0).Text, "yyyymmdd") And D1!FechaEnajenacion <= Format(Fecha(1).Text, "yyyymmdd") Then
                   SWImprime = True
                Else
                   SWImprime = False
                End If
                '----- Obtengo Valores
                VFecha = Format(Mid(D1!FechaEnajenacion, 7, 2) + "/" + Mid(D1!FechaEnajenacion, 5, 2) + "/" + Mid(D1!FechaEnajenacion, 1, 4), "dd-mmm-yyyy")
                VFechaOrden = D1!FechaEnajenacion
                VEstatus = D1!Estatus
             Else
                '----- Valido Rango de Fechas de Extemporánea
                If D1!FechaExtemporanea >= Format(Fecha(0).Text, "yyyymmdd") And D1!FechaExtemporanea <= Format(Fecha(1).Text, "yyyymmdd") Then
                   SWImprime = True
                Else
                   SWImprime = False
                End If
                '----- Obtengo Valores
                VFecha = Format(Mid(D1!FechaExtemporanea, 7, 2) + "/" + Mid(D1!FechaExtemporanea, 5, 2) + "/" + Mid(D1!FechaExtemporanea, 1, 4), "dd-mmm-yyyy")
                VFechaOrden = D1!FechaExtemporanea
                VEstatus = D1!EstatusExtemporanea
             End If
             '----- Obtengo Descripciones
             If SWImprime = True Then
                VUsuario = DameUsuario(D1!NoUsuario)
                VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
                VTipoCliente = DameClasificacionCliente(DameNumeroClasificacionCliente(D1!NoCliente))
                VPrestamos = DameCuantosPrestamosTieneCliente(D1!NoCliente)
                VAdjudicadas = DameCuantasAdjudicadasTieneCliente(D1!NoCliente)
                '----- Determino Categorías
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
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 Kilates
                   If D1!Valor02 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 14 Kilates
                   If D1!Valor03 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 18 Kilates
                   If D1!Valor04 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 21 Kilates
                   If D1!Valor05 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico ORO FINO
                   If D1!Valor06 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico MEDALLA
                   If D1!Valor07 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor07 & ", " & D1!Costo07 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2 PESOS ORO
                   If D1!Valor08 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2 PESOS ORO', 8, '$2 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor08 * 1.7 & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 2.5 PESOS ORO
                   If D1!Valor09 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2.5 PESOS ORO', 9, '$2.5 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor09 * 2.1 & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 5 PESOS ORO
                   If D1!Valor10 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '5 PESOS ORO', 10, '$5 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor10 * 4.1 & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 10 PESOS ORO
                   If D1!Valor11 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '10 PESOS ORO', 11, '$10 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor11 * 8.3 & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 20 PESOS ORO
                   If D1!Valor12 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '20 PESOS ORO', 12, '$20 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor12 * 16.6 & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                      SBUFFER.Execute (Sql)
                      If SwPrestamo = False Then SwPrestamo = True
                   End If
                   '----- Verifico 50 PESOS ORO
                   If D1!Valor13 <> 0 Then
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                            "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '50 PESOS ORO', 13, '$50 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                            IIf(SwPrestamo = False, VPrestamos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicadas, 0) & ", " & D1!Valor13 * 41.6 & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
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
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, Valor04, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario, Descripcion02) " & _
                         "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & VDescripcion & "', 0, ' ', " & D1!Prestamo & ", " & D1!Prestamo & ", " & VPrestamos & ", " & _
                         VAdjudicadas & ", 0, 0, " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "', '" & VEstatus & "')"
                   SBUFFER.Execute (Sql)
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Boletas Adjudicadas y Extemporáneas con Historial
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 9
       VCRReporte = "Sicae0208020308.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "BOLETAS ADJUDICADAS Y EXTEMPORANEAS CON HISTORIAL"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Usuario": CRParametros(8) = "USUARIO: " + Usuario.Text
       TCRParametros(9) = "Rango": CRParametros(9) = "RANGO DE FECHAS: " + Format(Fecha(0).Text, "dd-mmm-yyyy") + " AL " + Format(Fecha(1).Text, "dd-mmm-yyyy")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: BOLETAS ADJUDICADAS Y EXTEMPORANEAS CON HISTORIAL"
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
    CatFechas(1).Enabled = True
    CategoriaPrestamo.Enabled = True
    Usuario.Enabled = True
    SwSALIR = 0
    CategoriaPrestamo.SetFocus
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
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CargaCategoriasPrestamos()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaPrestamo.Clear
       CategoriaPrestamo.AddItem "TODAS"
       While Not D1.EOF
             '----- Agrego Categoría de Préstamo
             CategoriaPrestamo.AddItem Format(D1!NoCategoria, "000") + ": " + Trim(D1!NombreCategoria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       CategoriaPrestamo.ListIndex = 0
    End If
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Usuario.Clear
       Usuario.AddItem "TODOS"
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Usuario.ListIndex = 0
    End If
End Sub
