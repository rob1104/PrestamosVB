VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosBoletasExtemporaneasTipoPrestamo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Boletas Extemporáneas por Tipo de Prestamo"
   ClientHeight    =   3105
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12405
   Icon            =   "SisCasaEmpeño0208020123.frx":0000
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
         Picture         =   "SisCasaEmpeño0208020123.frx":030A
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
         Picture         =   "SisCasaEmpeño0208020123.frx":0614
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
            Picture         =   "SisCasaEmpeño0208020123.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020123.frx":34DA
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
Attribute VB_Name = "MBReportesDiariosBoletasExtemporaneasTipoPrestamo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*****************************************************************************************************
'
'   FORMA       : MBReportesDiariosBoletasExtemporaneasTipoPrestamo
'   ARCHIVO     : SisCasaEmpeño0208020123.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: BOLETAS EXTEMPORANEAS POR TIPO DE PRESTAMOS
'   FECHA INICIO: 22-ENE-2014
'   FECHA U.MOD.: 22-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*****************************************************************************************************
Option Explicit
Dim NombreReporte As String
Dim NombreRPT As String
Dim VCapitalRecuperado As Double
Dim VInteresCobrado As Double
Dim VUsuario As String
Dim VCategoria As String
Dim VCliente As String
Dim VDescripcion As String
Dim VTipoPrestamo As String
Dim VBonificaciones As Double
Dim VValores(30) As Double
Dim DValores(30) As String
Dim DPValores(30) As String
Dim IndicePARAMETRO As Integer
Dim VPrestamoPF As Double
Dim VComisionPF As Double
Dim VBonificacionPF As Double
Dim VPrestamoTR As Double
Dim VComisionTR As Double
Dim VBonificacionTR As Double
Dim VPrestamoCOM As Double
Dim VComisionCOM As Double
Dim VBonificacionCOM As Double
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
    TipoPrestamo.AddItem "COMPRAS"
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
       Sql1 = " AND SICAEBoletas.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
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
          Sql3 = " AND SICAEBoletas.TipoPrestamo = 'TR' AND SICAEBoletas.Periodo <> 1 "
       Else
          If TipoPrestamo.Text = "COMPRAS" Then
             Sql3 = " AND SICAEBoletas.TipoPrestamo = 'TR' AND SICAEBoletas.Periodo = 1 "
          Else
             Sql3 = " AND SICAEBoletas.TipoPrestamo = 'PF' "
          End If
       End If
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    '----- Genero Buffer de Impresión
    GeneraBoletasExtemporaneas
    NombreRPT = "Sicae0208020123.RPT"
    NombreReporte = "BOLETAS EXTEMPORANEAS POR TIPO DE PRESTAMO [" + TipoPrestamo.Text + "]"
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER"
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
    '----- Reporte de Boletas Extemporáneas por Tipo de Préstamo
    IndicePARAMETRO = 0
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
    For I = 1 To 27
        IndicePARAMETRO = IndicePARAMETRO + 1
        '----- Incremento Parámetro
        VCRParametros = VCRParametros + 1
        '----- Mando Parámetro al Reporte
        TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
    Next I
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
Private Sub GeneraBoletasExtemporaneas()
    '*********************************************
    '*                                           *
    '*     BOLETAS EXTEMPORANEAS LIQUIDADAS      *
    '*                                           *
    '*********************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Boletas Extemporáneas Liquidadas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "EstatusExtemporanea = 'LE' AND " & _
               "(FechaExtemporanea >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaExtemporanea <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2 & Sql3
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VPrestamoPF = 0: VComisionPF = 0: VBonificacionPF = 0
       VPrestamoTR = 0: VComisionTR = 0: VBonificacionTR = 0
       VPrestamoCOM = 0: VComisionCOM = 0: VBonificacionCOM = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "BOLETAS EXTEMPORANEAS POR TIPO DE PRESTAMO  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 30: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(D1!NoSucursal, D1!Folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 70)
             '----- Obtengo Tipo de Prestamo
             If D1!TipoPrestamo = "PF" Then
                '----- P A G O S
                VTipoPrestamo = "PF"
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VTipoPrestamo = "TR"
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo = 1 Then
                '----- C O M P R A S
                VTipoPrestamo = "CO"
             End If
             '----- Obtengo Nombre de Categoría
             VCategoria = DameNombreCategoria(D1!NoCategoria)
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
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D1!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D1!Folio)
             End If
             '----- Sumarizo por Tipo de Sistema de PRESTAMO
             If D1!TipoPrestamo = "PF" Then
                '----- P A G O S
                VPrestamoPF = VPrestamoPF + D1!LiquidacionCapitalExtemporanea
                VComisionPF = VComisionPF + D1!LiquidacionComisionExtemporanea
                VBonificacionPF = VBonificacionPF + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VPrestamoTR = VPrestamoTR + D1!LiquidacionCapitalExtemporanea
                VComisionTR = VComisionTR + D1!LiquidacionComisionExtemporanea
                VBonificacionTR = VBonificacionTR + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo = 1 Then
                '----- C O M P R A S
                VPrestamoCOM = VPrestamoCOM + D1!LiquidacionCapitalExtemporanea
                VComisionCOM = VComisionCOM + D1!LiquidacionComisionExtemporanea
                VBonificacionCOM = VBonificacionCOM + VBonificaciones
             End If
             '----- Inserto Folios Posibles para Liquidar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Categoria, TipoPrestamo, InteresCobrado) " & _
                   "VALUES(" & D1!Folio & ", '" & Trim(VCliente) & "', '" & VDescripcion & "', " & D1!LiquidacionCapitalExtemporanea & ", " & D1!LiquidacionComisionExtemporanea & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & _
                   VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & VValores(22) & ", " & VValores(23) & ", " & VValores(24) & ", " & VValores(25) & ", " & _
                   VValores(26) & ", " & VValores(27) & ", '" & VCategoria & "', '" & VTipoPrestamo & "', " & VBonificaciones & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Inserto Valores Acumulados
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
    Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09) " & _
          "VALUES(" & VPrestamoPF & ", " & VComisionPF & ", " & VBonificacionPF & ", " & VPrestamoTR & ", " & VComisionTR & ", " & VBonificacionTR & ", " & _
          VPrestamoCOM & ", " & VComisionCOM & ", " & VBonificacionCOM & ")"
    SBUFFER.Execute (Sql)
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
    DValores(16) = "MONEDAS 2 PESOS:"
    DValores(17) = "MONEDAS 2.5 PESOS:"
    DValores(18) = "MONEDAS 5 PESOS:"
    DValores(19) = "MONEDAS 10 PESOS:"
    DValores(20) = "MONEDAS 20 PESOS:"
    DValores(21) = "MONEDAS 50 PESOS:"
    DPValores(1) = "LEY 500:"
    DPValores(2) = "LEY 720:"
    DPValores(3) = "LEY 900:"
    DPValores(4) = "LEY 925:"
    DPValores(5) = "LEY 999:"
    DPValores(6) = "JOYERIA 925:"
    DValores(22) = "LEY 500:"
    DValores(23) = "LEY 720:"
    DValores(24) = "LEY 900:"
    DValores(25) = "LEY 925:"
    DValores(26) = "LEY 999:"
    DValores(27) = "JOYERIA 925:"
End Sub


