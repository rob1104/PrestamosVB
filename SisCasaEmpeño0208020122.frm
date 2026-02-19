VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosPrestamosTipoPrestamo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Préstamos por Tipo de Prestamo"
   ClientHeight    =   3105
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12405
   Icon            =   "SisCasaEmpeño0208020122.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   12405
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   2235
      Left            =   60
      TabIndex        =   8
      Top             =   840
      Width           =   12315
      Begin VB.ComboBox TipoPrestamo 
         Height          =   315
         Left            =   1740
         TabIndex        =   6
         Top             =   1380
         Width           =   4395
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
         ScaleWidth      =   11955
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1740
         Width           =   12015
      End
      Begin VB.ComboBox Usuario 
         Height          =   315
         Left            =   1740
         TabIndex        =   4
         Top             =   660
         Width           =   10455
      End
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1740
         TabIndex        =   5
         Top             =   1020
         Width           =   4395
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3000
         Picture         =   "SisCasaEmpeño0208020122.frx":030A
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
         Left            =   5700
         Picture         =   "SisCasaEmpeño0208020122.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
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
         Left            =   4440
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
      Begin VB.Label Label1 
         Caption         =   "Tipo de Préstamo:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   1440
         Width           =   1935
      End
      Begin VB.Label Label6 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   10
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3480
         TabIndex        =   9
         Top             =   360
         Width           =   1155
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   12405
      _ExtentX        =   21881
      _ExtentY        =   1588
      ButtonWidth     =   3598
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F6 Confirmar          "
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
      Top             =   3540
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
            Picture         =   "SisCasaEmpeño0208020122.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020122.frx":34DA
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
Attribute VB_Name = "MBReportesDiariosPrestamosTipoPrestamo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosPrestamosTipoPrestamo
'   ARCHIVO     : SisCasaEmpeño0208020122.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: PRESTAMOS POR TIPO DE PRESTAMOS
'   FECHA INICIO: 20-ENE-2014
'   FECHA U.MOD.: 20-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim NombreReporte As String
Dim NombreRPT As String
Dim VCapitalRecuperado As Double
Dim VInteresCobrado As Double
Dim VUsuario As String
Dim VCategoria As String
Dim VCliente As String
Dim PValores(30) As Double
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
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Cargo Usuarios
    CargaUsuarios
    '----- Cargo Categorías Préstamos
    CategoriaPrestamo.AddItem "ORO"
    CategoriaPrestamo.AddItem "APARATOS"
    CategoriaPrestamo.AddItem "TODAS"
    CategoriaPrestamo.ListIndex = 0
    '----- Cargo Tipos de Préstamo
    TipoPrestamo.AddItem "TRADICIONAL"
    TipoPrestamo.AddItem "PAGOS"
    TipoPrestamo.AddItem "TODOS"
    TipoPrestamo.ListIndex = 0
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
    Frame1.Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Usuario.Enabled = False
    CategoriaPrestamo.Enabled = False
    TipoPrestamo.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    Sql1 = "": Sql2 = "": Sql3 = ""
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Valido Categoría de Préstamo
    If CategoriaPrestamo.Text <> "TODAS" Then
       If CategoriaPrestamo.Text = "ORO" Then
          Sql2 = " AND SICAEBoletas.NoCategoria IN (1,2,3,4,6,7) "
       Else
          Sql2 = " AND SICAEBoletas.NoCategoria IN (5) "
       End If
    End If
    '----- Valido Tipo de Préstamo
    If TipoPrestamo.Text <> "TODOS" Then
       If TipoPrestamo.Text = "TRADICIONAL" Then
          Sql3 = " AND SICAEBoletas.TipoPrestamo = 'TR' "
       Else
          Sql3 = " AND SICAEBoletas.TipoPrestamo = 'PF' "
       End If
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    '----- Genero Buffer de Impresión
    GeneraPrestamosNuevos
    NombreRPT = "Sicae0208020122.RPT"
    NombreReporte = "PRESTAMOS NUEVOS [" + TipoPrestamo.Text + "]"
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Frame1.Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Usuario.Enabled = True
       CategoriaPrestamo.Enabled = True
       TipoPrestamo.Enabled = True
       Avance.Cls
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte de Préstamos Nuevos por Tipo de Préstamo
    SCRParametro = "": SCROrden = 0
    VCRParametros = 10
    VCRReporte = NombreRPT
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = NombreReporte
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "RANGO DE FECHA: DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "Usuario": CRParametros(9) = "USUARIO: " + Usuario.Text
    TCRParametros(10) = "Categoria": CRParametros(10) = "CATEGORIA: " + CategoriaPrestamo.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: " + NombreReporte
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Usuario.Enabled = True
    CategoriaPrestamo.Enabled = True
    TipoPrestamo.Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub TipoReporte_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoPrestamo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoPrestamo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
Private Sub CargaUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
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
Private Sub GeneraPrestamosNuevos()
    '********************************************
    '*                                          *
    '*     P R E S T A M O S    N U E V O S     *
    '*                                          *
    '********************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                 "SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                 "SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, " & _
                 "SICAEMovimientosCaja.HoraMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                   "SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus, SICAEMovimientosCaja.Importe, " & _
                   "SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento " & _
          "HAVING SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                 "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' " & Sql1 & Sql2 & Sql3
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
             UpdateStatus NARANJA, "PRESTAMOS NUEVOS POR TIPO DE PRESTAMO  ", Avance, Contador / Registros, True
             '----- Obtengo Capital e Interes Recuparado
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = D1!Importe: PValores(2) = D1!Interes: PValores(3) = VCapitalRecuperado: PValores(4) = VInteresCobrado: PValores(9) = 1: PValores(11) = D1!Importe + D1!Interes
                PValores(5) = 0: PValores(6) = 0: PValores(7) = 0: PValores(8) = 0: PValores(10) = 0: PValores(12) = 0
             Else
                '----- Tradicional
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(4) = 0: PValores(9) = 0: PValores(11) = 0
                PValores(5) = D1!Importe: PValores(6) = D1!Interes: PValores(7) = VCapitalRecuperado: PValores(8) = VInteresCobrado: PValores(10) = 1: PValores(12) = D1!Importe + D1!Interes
             End If
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, CapitalRecuperado, InteresPorCobrar, InteresCobrado, Estatus, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Descripcion07, NoPago) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!Folio & ", '" & VCliente & "', " & D1!Importe & ", " & VCapitalRecuperado & ", " & D1!Interes & ", " & VInteresCobrado & ", '" & D1!EstatusBoleta & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ", '" & D1!HoraMovimiento & "', " & D1!NoCliente & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
