VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAdjudicacionBoletasVencidas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Adjudicación: Boletas Vencidas"
   ClientHeight    =   2490
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9585
   Icon            =   "SisCasaEmpeño0208020202.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2490
   ScaleWidth      =   9585
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   7
      Top             =   900
      Width           =   9495
      Begin VB.ComboBox TipoSistema 
         Height          =   315
         Left            =   1620
         TabIndex        =   3
         Top             =   660
         Width           =   2055
      End
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   4920
         TabIndex        =   4
         Top             =   660
         Width           =   4455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   4920
         TabIndex        =   2
         Top             =   300
         Width           =   795
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2880
         Picture         =   "SisCasaEmpeño0208020202.frx":030A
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
         Left            =   1620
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
      Begin VB.Label Label5 
         Caption         =   "Tipo de Sistema:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   720
         Width           =   2355
      End
      Begin VB.Label Label1 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   3840
         TabIndex        =   10
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Días para Adjudicar:"
         Height          =   195
         Left            =   3360
         TabIndex        =   9
         Top             =   360
         Width           =   1635
      End
      Begin VB.Label LFecha 
         Caption         =   "Vencidas a Fecha:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   1395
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
      ScaleWidth      =   9435
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   2100
      Width           =   9495
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   9585
      _ExtentX        =   16907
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
      Left            =   0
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
            Picture         =   "SisCasaEmpeño0208020202.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020202.frx":31D0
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
Attribute VB_Name = "MBReportesAdjudicacionBoletasVencidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAdjudicacionBoletasVencidas
'   ARCHIVO     : SisCasaEmpeño0208020202.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: ADJUDICACION: BOLETAS VENCIDAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 29-ENE-2012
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
Dim VValores(30) As Double
Dim DValores(30) As String
Dim IndicePARAMETRO As Integer
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
Dim VNumeroPlazos As Integer
Dim VPeriodo As String
Dim VNoCliente As Long
Dim VFechaUltimoPago As String
Dim VNumeroPlazo As Integer
Dim VTelefono As String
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
Private Sub Categoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Categoria_KeyPress(KeyAscii As Integer)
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
    '----- Cargo Categorìas
    CargaCategorias
    '----- Determino Tipo de Sistema
    TipoSistema.AddItem "TRADICIONAL"
    TipoSistema.AddItem "PAGOS"
    TipoSistema.ListIndex = 0
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Determino Longitudes de Campos
    Campo(0).MaxLength = 3
    '----- Defino Campos
    Campo(0).Text = DiasEnajenarGLOBAL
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
    Campo(0).Enabled = False
    CatFechas(0).Enabled = False
    Categoria.Enabled = False
    TipoSistema.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Campo(0).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Cargo Parámetros del Reporte
    CargaParametrosReporte
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    Screen.MousePointer = 11
    IndicePARAMETRO = 0
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Vigentes
    If Trim(Categoria.Text) = "TODAS LAS CATEGORIAS" Then
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "TipoPrestamo = '" & IIf(TipoSistema.Text = "PAGOS", "PF", "TR") & "' AND " & _
                                              "Estatus = 'PE' " & _
                                              "ORDER BY Folio"
    Else
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "TipoPrestamo = '" & IIf(TipoSistema.Text = "PAGOS", "PF", "TR") & "' AND " & _
                                              "Estatus = 'PE' AND " & _
                                              "NoCategoria = " & DameNumeroCategoria(Categoria.Text) & " " & _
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
             UpdateStatus NARANJA, "BOLETAS VENCIDAS  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 30: VValores(I) = 0: Next I
             InteresPASO = 0: ImportePASO = 0: PagosPASO = 0: AjustePASO = 0
             VCapitalCobrado = 0: VInteresCobrado = 0: VPeriodo = " "
             '----- Separo Valores de Pagos y Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Obtengo Capital Cobrado
                VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D1!Folio)
                '----- Obtengo Interes Cobrado
                VInteresCobrado = InteresPASO
                '----- Determino Período
                VPeriodo = Left(DamePeriodo(D1!Periodo), 3)
             End If
             '----- Obtengo Teléfono de Cliente
             VTelefono = Trim(DameTelefonoCliente(D1!NoCliente))
             '----- Determino Cliente
             If VCapitalCobrado + VInteresCobrado <> 0 Then
                VCliente = AjustaIzq("[" & D1!NoCliente & "] " & Left(Trim(DameNombreCliente(D1!NoCliente)), 55) & " " & VTelefono, 70)
             Else
                VCliente = AjustaIzq(Left(Trim(DameNombreCliente(D1!NoCliente)), 55) & " " & VTelefono, 70)
             End If
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio))
             '----- Guardo Kilatejes
             Select Case D1!NoCategoria
                    Case Is = 1
                         VValores(1) = D1!Valor01
                         VValores(2) = D1!Valor02
                         VValores(3) = D1!Valor03
                         VValores(4) = D1!Valor04
                         VValores(5) = D1!Valor05
                         VValores(6) = D1!Valor06
                         VValores(7) = D1!Valor07
                         VValores(16) = D1!Valor08 * 1.7
                         VValores(17) = D1!Valor09 * 2.1
                         VValores(18) = D1!Valor10 * 4.1
                         VValores(19) = D1!Valor11 * 8.3
                         VValores(20) = D1!Valor12 * 16.6
                         VValores(21) = D1!Valor13 * 41.6
                    Case Is = 2
                         VValores(2) = D1!Valor01
                         VValores(3) = D1!Valor02
                         VValores(4) = D1!Valor03
                         VValores(8) = D1!Valor04
                         VValores(9) = D1!Valor05
                         VValores(10) = D1!Valor06
                    Case Is = 3
                         VValores(11) = D1!Valor01
                         VValores(12) = D1!Valor02
                         VValores(13) = D1!Valor03
                         VValores(14) = D1!Valor04
                         VValores(15) = D1!Valor05
                    Case Is = 7
                         VValores(22) = D1!Valor01
                         VValores(23) = D1!Valor02
                         VValores(24) = D1!Valor03
                         VValores(25) = D1!Valor04
                         VValores(26) = D1!Valor05
                         VValores(27) = D1!Valor06
             End Select
             '----- Obtengo Cuantas Prorrogas tuvo la Boleta
             VNumeroPlazo = DameCuantosPlazos(NoSucursalGLOBAL, D1!Folio)
             '----- Valido si la Boleta tiene Prorroga
             VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, D1!Folio)
             If VFechaPlazo <> "N" Then
                If CDate(VFechaPlazo) >= CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) Then
                   VPlazo = "S"
                Else
                   VPlazo = "N"
                End If
             Else
                VPlazo = "N"
             End If
             '----- Valido Compras de ORO y APARATOS
             If D1!Periodo = 1 And D1!TipoPrestamo = "TR" Then
                '*****************************************************************************
                '*                                                                           *
                '*     C O M P R A    D E    O R O,    P L A T A    Y    A P A R A T O S     *
                '*                                                                           *
                '*****************************************************************************
                VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, D1!Folio)
                '----- Inserto Folios Posibles para Adjudicar por COMPRA
                Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, FechaVencimiento, DFechaVencimiento, Descripcion, Marca, DiasVencidos, Prestamo, Interes, Prorroga, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, CapitalCobrado, InteresCobrado, Pagos, Cuantos, NumeroProrrogas, Periodo, FechaUltimoPago, TipoPrestamo, Categoria) " & _
                      "VALUES(" & D1!Folio & ", '" & VCliente & "', '" & VFechaVencimiento & "', '" & Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', '" & Trim(VDescripcion) & "', 'S', " & VDiasVencidos & ", " & D1!Prestamo & ", " & D1!Interes & ", " & IIf(VPlazo = "S", 1, 2) & ", " & _
                      VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & _
                      VCapitalCobrado & ", " & VInteresCobrado & ", " & PagosPASO & ", " & D1!Pagos & ", " & VNumeroPlazo & ", '" & VPeriodo & "', '" & VFechaUltimoPago & "', '" & D1!TipoPrestamo & "', '" & D1!NoCategoria & "')"
                SBUFFER.Execute (Sql)
             Else
                '----- Obtengo Fecha de Vencimiento para Adjudicación
                If D1!TipoPrestamo = "PF" Then
                   VFechaVencimiento = DameFechaVencimientoAdjudicacionFijos(NoSucursalGLOBAL, D1!Folio)
                Else
                   VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, D1!Folio)
                End If
                If Len(Trim(VFechaVencimiento)) <> 0 Then
                   '----- Calculo Días Vencidos
                   VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")), CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")))
                   '**************************************************************
                   '*                                                            *
                   '*     R E S T O    D E    L A    A D J U D I C A C I O N     *
                   '*                                                            *
                   '**************************************************************
                   '----- Valido Días Vencidos
                   If VDiasVencidos >= Val(Campo(0).Text) Then
                      '----- Obtengo Fecha de Ultimo Pago
                      If D1!TipoPrestamo = "PF" Then
                         '----- Para Pagos
                         VFechaUltimoPago = DameUltimaFechaPago(NoSucursalGLOBAL, D1!Folio)
                         If VFechaUltimoPago <> "No Pagos" Then
                            If Val(Format(VFechaUltimoPago, "yyyymmdd")) > Val(Format(Fecha(0).Text, "yyyymmdd")) Then
                               GoTo Continua
                            End If
                         End If
                      Else
                         '----- Para Tradicional
                         VFechaUltimoPago = " "
                      End If
                      '----- Inserto Folios Posibles para Adjudicar
                      Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, FechaVencimiento, DFechaVencimiento, Descripcion, Marca, DiasVencidos, Prestamo, Interes, Prorroga, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, CapitalCobrado, InteresCobrado, Pagos, Cuantos, NumeroProrrogas, Periodo, FechaUltimoPago, TipoPrestamo) " & _
                            "VALUES(" & D1!Folio & ", '" & VCliente & "', '" & VFechaVencimiento & "', '" & Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', '" & Trim(VDescripcion) & "', 'S', " & VDiasVencidos & ", " & D1!Prestamo & ", " & D1!Interes & ", " & IIf(VPlazo = "S", 1, 2) & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & _
                            VValores(9) & ", " & VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & VValores(22) & ", " & VValores(23) & ", " & VValores(24) & ", " & VValores(25) & ", " & VValores(26) & ", " & VValores(27) & ", " & VCapitalCobrado & ", " & VInteresCobrado & ", " & PagosPASO & ", " & D1!Pagos & ", " & _
                            VNumeroPlazos & ", '" & VPeriodo & "', '" & VFechaUltimoPago & "', '" & D1!TipoPrestamo & "')"
                      SBUFFER.Execute (Sql)
                   End If
                End If
             End If
Continua:
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Boletas Vencidas
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 10
       VCRReporte = "Sicae0208020202.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "BOLETAS VENCIDAS"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Categoria": CRParametros(8) = Categoria.Text
       TCRParametros(9) = "FechaVencidas": CRParametros(9) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(10) = "TipoPrestamo": CRParametros(10) = TipoSistema.Text
       For I = 1 To 27
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
       Next I
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: BOLETAS VENCIDAS"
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
    Campo(0).Enabled = True
    CatFechas(0).Enabled = True
    Categoria.Enabled = True
    TipoSistema.Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub TipoSistema_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoSistema_KeyPress(KeyAscii As Integer)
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
Private Sub CargaParametrosReporte()
    '----- Cargo Parámetros del Reporte
    DValores(1) = "8 K:"
    DValores(2) = "10 K:"
    DValores(3) = "14 K:"
    DValores(4) = "18 K:"
    DValores(5) = "21 K:"
    DValores(6) = "ORO FINO:"
    DValores(7) = "MEDALLA:"
    DValores(8) = "PLATA PALADIO:"
    DValores(9) = "PLATINO:"
    DValores(10) = "QUILATES:"
    DValores(11) = "ORO:"
    DValores(12) = "ACERO ORO:"
    DValores(13) = "ACERO:"
    DValores(14) = "PIEL:"
    DValores(15) = "RELOJES OTROS:"
    DValores(16) = "MON 2 PESOS:"
    DValores(17) = "MON 2.5 PESOS:"
    DValores(18) = "MON 5 PESOS:"
    DValores(19) = "MON 10 PESOS:"
    DValores(20) = "MON 20 PESOS:"
    DValores(21) = "MON 50 PESOS:"
    DValores(22) = "LEY 500:"
    DValores(23) = "LEY 720:"
    DValores(24) = "LEY 900:"
    DValores(25) = "LEY 925:"
    DValores(26) = "LEY 999:"
    DValores(27) = "JOYERIA 925:"
End Sub
Private Sub CargaCategorias()
    '----- Cargo Categorías
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Categoria.Clear
       Categoria.AddItem "TODAS LAS CATEGORIAS"
       While Not D0.EOF
             '----- Agrego Categoría
             Categoria.AddItem Trim(D0!NombreCategoria)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub

