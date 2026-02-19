VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAdjudicacionAdjudicacionesExtemporaneasPrecioVenta 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Adjudicación: Adjudicaciones y Extemporáneas con Precio de Venta"
   ClientHeight    =   5565
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10800
   Icon            =   "SisCasaEmpeño0208020206.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   10800
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   60
      TabIndex        =   21
      Top             =   900
      Width           =   10695
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   12
         Left            =   3840
         TabIndex        =   18
         Top             =   3360
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   11
         Left            =   3840
         TabIndex        =   17
         Top             =   3000
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   10
         Left            =   3840
         TabIndex        =   16
         Top             =   2640
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   9
         Left            =   3840
         TabIndex        =   15
         Top             =   2280
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   8
         Left            =   3840
         TabIndex        =   14
         Top             =   1920
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   7
         Left            =   3840
         TabIndex        =   13
         Top             =   1560
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   6
         Left            =   1200
         TabIndex        =   12
         Top             =   3720
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   5
         Left            =   1200
         TabIndex        =   11
         Top             =   3360
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   4
         Left            =   1200
         TabIndex        =   10
         Top             =   3000
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   3
         Left            =   1200
         TabIndex        =   9
         Top             =   2640
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   2
         Left            =   1200
         TabIndex        =   8
         Top             =   2280
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   1200
         TabIndex        =   7
         Top             =   1920
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1200
         TabIndex        =   6
         Top             =   1560
         Width           =   1455
      End
      Begin VB.ComboBox TipoSistema 
         Height          =   315
         Left            =   6780
         TabIndex        =   5
         Top             =   660
         Width           =   3795
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2460
         Picture         =   "SisCasaEmpeño0208020206.frx":030A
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
         Left            =   5220
         Picture         =   "SisCasaEmpeño0208020206.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.ComboBox TipoReporte 
         Height          =   315
         Left            =   6780
         TabIndex        =   4
         Top             =   300
         Width           =   3795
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
         Left            =   1200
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
      Begin VB.Label Label4 
         Caption         =   "Joyería 925:"
         Height          =   195
         Index           =   6
         Left            =   2880
         TabIndex        =   39
         Top             =   3420
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Ley 999:"
         Height          =   195
         Index           =   5
         Left            =   2880
         TabIndex        =   38
         Top             =   3060
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Ley 925:"
         Height          =   195
         Index           =   4
         Left            =   2880
         TabIndex        =   37
         Top             =   2700
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Ley 900:"
         Height          =   195
         Index           =   3
         Left            =   2880
         TabIndex        =   36
         Top             =   2340
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Ley 720:"
         Height          =   195
         Index           =   2
         Left            =   2880
         TabIndex        =   35
         Top             =   1980
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Ley 500:"
         Height          =   195
         Index           =   1
         Left            =   2880
         TabIndex        =   34
         Top             =   1620
         Width           =   1635
      End
      Begin VB.Label Label10 
         Caption         =   "Medalla:"
         Height          =   195
         Left            =   240
         TabIndex        =   33
         Top             =   3780
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Oro Fino:"
         Height          =   195
         Left            =   240
         TabIndex        =   32
         Top             =   3420
         Width           =   1635
      End
      Begin VB.Label Label8 
         Caption         =   "21 K:"
         Height          =   195
         Left            =   240
         TabIndex        =   31
         Top             =   3060
         Width           =   1635
      End
      Begin VB.Label Label7 
         Caption         =   "18 K:"
         Height          =   195
         Left            =   240
         TabIndex        =   30
         Top             =   2700
         Width           =   1635
      End
      Begin VB.Label Label6 
         Caption         =   "14 K:"
         Height          =   195
         Left            =   240
         TabIndex        =   29
         Top             =   2340
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "10 K:"
         Height          =   195
         Left            =   240
         TabIndex        =   28
         Top             =   1980
         Width           =   1635
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PRECIOS DE VENTA"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   27
         Top             =   1080
         Width           =   10455
      End
      Begin VB.Label Label4 
         Caption         =   "8 K:"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   26
         Top             =   1620
         Width           =   1635
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Sistema:"
         Height          =   195
         Left            =   5700
         TabIndex        =   25
         Top             =   720
         Width           =   2355
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3000
         TabIndex        =   23
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo Reporte:"
         Height          =   195
         Left            =   5700
         TabIndex        =   22
         Top             =   360
         Width           =   2355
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
      ScaleWidth      =   10635
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   5160
      Width           =   10695
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   10800
      _ExtentX        =   19050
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
      Left            =   120
      Top             =   7140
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
            Picture         =   "SisCasaEmpeño0208020206.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020206.frx":34DA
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
Attribute VB_Name = "MBReportesAdjudicacionAdjudicacionesExtemporaneasPrecioVenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*****************************************************************************************************************
'
'   FORMA       : MBReportesAdjudicacionAdjudicacionesExtemporaneasPrecioVenta
'   ARCHIVO     : SisCasaEmpeño0208020206.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: ADJUDICACION: ADJUDICACIONES Y EXTEMPORANEAS CON PRECIO DE VENTA
'   FECHA INICIO: 14-SEP-2012
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*****************************************************************************************************************
Option Explicit
Dim VDescripcion As String
Dim VValores(30) As Double
Dim DValores(30) As String
Dim IndicePARAMETRO As Integer
Dim VFecha As String
Dim VBonificaciones As Double
Dim VPrestamoPF As Double
Dim VComisionPF As Double
Dim VBonificacionPF As Double
Dim VPrestamoTR As Double
Dim VComisionTR As Double
Dim VBonificacionTR As Double
Dim VPrestamoCOM As Double
Dim VComisionCOM As Double
Dim VBonificacionCOM As Double
Dim VCategoria As String
Dim VAbonitos As Double
Dim SwPRESTAMO As Boolean
Dim VFolioAdjudicacion As Long
Dim VNombreReporte As String
Dim VPrecioBoleta As Double
Dim VPrecioBoletaPF As Double
Dim VPrecioBoletaTR As Double
Dim VPrecioBoletaCOM As Double
Dim VDiferenciaPF As Double
Dim VDiferenciaTR As Double
Dim VDiferenciaCOM As Double
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "######0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 8 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "$###,##0.00")
    Campo(Index).BackColor = WHITE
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
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Determino Tipo de Reporte
    TipoReporte.AddItem "ADJUDICACIONES ORO"
    TipoReporte.AddItem "EXTEMPORANEAS ORO"
    TipoReporte.ListIndex = 0
    '----- Determino Tipo de Sistema
    TipoSistema.AddItem "TRADICIONAL"
    TipoSistema.AddItem "PAGOS"
    TipoSistema.ListIndex = 0
    '----- Defino Longitudes Máximas de Campos de Captura
    Campo(0).MaxLength = 11
    Campo(1).MaxLength = 11
    Campo(2).MaxLength = 11
    Campo(3).MaxLength = 11
    Campo(4).MaxLength = 11
    Campo(5).MaxLength = 11
    Campo(6).MaxLength = 11
    Campo(7).MaxLength = 11
    Campo(8).MaxLength = 11
    Campo(9).MaxLength = 11
    Campo(10).MaxLength = 11
    Campo(11).MaxLength = 11
    Campo(12).MaxLength = 11
    '----- Defino Valor Inicial de Campos de Captura
    Campo(0).Text = "$0.00"
    Campo(1).Text = "$0.00"
    Campo(2).Text = "$0.00"
    Campo(3).Text = "$0.00"
    Campo(4).Text = "$0.00"
    Campo(5).Text = "$0.00"
    Campo(6).Text = "$0.00"
    Campo(7).Text = "$0.00"
    Campo(8).Text = "$0.00"
    Campo(9).Text = "$0.00"
    Campo(10).Text = "$0.00"
    Campo(11).Text = "$0.00"
    Campo(12).Text = "$0.00"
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
    TipoReporte.Enabled = False
    TipoSistema.Enabled = False
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    Campo(3).Enabled = False
    Campo(4).Enabled = False
    Campo(5).Enabled = False
    Campo(6).Enabled = False
    Campo(7).Enabled = False
    Campo(8).Enabled = False
    Campo(9).Enabled = False
    Campo(10).Enabled = False
    Campo(11).Enabled = False
    Campo(12).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    IndicePARAMETRO = 0
    SwSALIR = 1
    '----- Cargo Parámetros del Reporte
    CargaParametrosReporte
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM AdjudicacionesExtemporaneasBUFFER")
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios
    If TipoReporte.Text = "EXTEMPORANEAS ORO" Then
       Sql = "SELECT LiquidacionCapitalExtemporanea AS ValorPrestamo, LiquidacionComisionExtemporanea AS ValorComision, " & _
                    "FechaExtemporanea AS ValorFecha, * " & _
             "FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                     "EstatusExtemporanea = 'LE' AND " & _
                                     "NoCategoria IN (1,7) AND " & _
                                     "TipoPrestamo = '" & IIf(TipoSistema.Text = "TRADICIONAL", "TR", "PF") & "' AND " & _
                                    "(FechaExtemporanea >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                     "FechaExtemporanea <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                     "ORDER BY Folio"
    Else
       Sql = "SELECT (Prestamo + Almacenaje) AS ValorPrestamo, (Administracion + Custodia + InteresDividido + IvaInteres) AS ValorComision, " & _
                     "FechaEnajenacion AS ValorFecha, * " & _
             "FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                     "NoCategoria IN (1,7) AND " & _
                                     "TipoPrestamo = '" & IIf(TipoSistema.Text = "TRADICIONAL", "TR", "PF") & "' AND " & _
                                     "Estatus = 'EN' AND " & _
                                    "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                     "FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                     "ORDER BY Folio"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Inicializo Valores
       VPrestamoPF = 0: VComisionPF = 0: VBonificacionPF = 0: VPrecioBoletaPF = 0: VDiferenciaPF = 0
       VPrestamoTR = 0: VComisionTR = 0: VBonificacionTR = 0: VPrecioBoletaTR = 0: VDiferenciaTR = 0
       VPrestamoCOM = 0: VComisionCOM = 0: VBonificacionCOM = 0: VPrecioBoletaCOM = 0: VDiferenciaCOM = 0
       For I = 1 To 30: VValores(I) = 0: Next I
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ADJUDICACIONES Y EXTEMPORANEAS CON PRECIO DE VENTA  ", Avance, Contador / Registros, True
             '----- Convierto Fecha
             VFecha = Format(Mid(D1!ValorFecha, 7, 2) + "/" + Mid(D1!ValorFecha, 5, 2) + "/" + Mid(D1!ValorFecha, 1, 4), "dd-mmm-yyyy")
             '----- Obtengo Folio de Adjudicación
             VFolioAdjudicacion = DameFolioAdjudicacion(NoSucursalGLOBAL, Format(VFecha, "yyyy"), Format(VFecha, "yyyymmdd"))
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio))
             '----- Guardo Kilatejes
             VPrecioBoleta = 0
             VValores(14) = VValores(14) + 1
             Select Case D1!NoCategoria
                    Case Is = 1
                         VValores(1) = VValores(1) + D1!Valor01
                         VValores(2) = VValores(2) + D1!Valor02
                         VValores(3) = VValores(3) + D1!Valor03
                         VValores(4) = VValores(4) + D1!Valor04
                         VValores(5) = VValores(5) + D1!Valor05
                         VValores(6) = VValores(6) + D1!Valor06
                         VValores(7) = VValores(7) + D1!Valor07
                    Case Is = 7
                         VValores(8) = VValores(8) + D1!Valor01
                         VValores(9) = VValores(9) + D1!Valor02
                         VValores(10) = VValores(10) + D1!Valor03
                         VValores(11) = VValores(11) + D1!Valor04
                         VValores(12) = VValores(12) + D1!Valor05
                         VValores(13) = VValores(13) + D1!Valor06
             End Select
             '----- Valido Categorías
             If D1!NoCategoria = 1 Then
                '*******************
                '*                 *
                '*      O R O      *
                '*                 *
                '*******************
                '----- Valido 8K
                If D1!Valor01 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor01 * Val(Format(Campo(0).Text, "000000000000.00")))
                End If
                '----- Valido 10K
                If D1!Valor02 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor02 * Val(Format(Campo(1).Text, "000000000000.00")))
                End If
                '----- Valido 14K
                If D1!Valor03 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor03 * Val(Format(Campo(2).Text, "000000000000.00")))
                End If
                '----- Valido 18K
                If D1!Valor04 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor04 * Val(Format(Campo(3).Text, "000000000000.00")))
                End If
                '----- Valido 21K
                If D1!Valor05 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor05 * Val(Format(Campo(4).Text, "000000000000.00")))
                End If
                '----- Valido ORO FINO
                If D1!Valor06 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor06 * Val(Format(Campo(5).Text, "000000000000.00")))
                End If
                '----- Valido MEDALLAS
                If D1!Valor07 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor07 * Val(Format(Campo(6).Text, "000000000000.00")))
                End If
             Else
                '***********************
                '*                     *
                '*      P L A T A      *
                '*                     *
                '***********************
                '----- Valido LEY 500
                If D1!Valor01 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor01 * Val(Format(Campo(7).Text, "000000000000.00")))
                End If
                '----- Valido LEY 720
                If D1!Valor02 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor02 * Val(Format(Campo(8).Text, "000000000000.00")))
                End If
                '----- Valido LEY 900
                If D1!Valor03 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor03 * Val(Format(Campo(9).Text, "000000000000.00")))
                End If
                '----- Valido LEY 925
                If D1!Valor04 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor04 * Val(Format(Campo(10).Text, "000000000000.00")))
                End If
                '----- Valido LEY 999
                If D1!Valor05 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor05 * Val(Format(Campo(11).Text, "000000000000.00")))
                End If
                '----- Valido JOYERIA 925
                If D1!Valor06 <> 0 Then
                   VPrecioBoleta = VPrecioBoleta + (D1!Valor06 * Val(Format(Campo(12).Text, "000000000000.00")))
                End If
             End If
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D1!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D1!Folio)
             End If
             If TipoReporte.Text = "EXTEMPORANEAS ORO" Then
                '----- Obtengo ABONITOS Aplicados en EXTEMPORANEAS
                VAbonitos = DameAbonitosAplicadosExtemporaneos(NoSucursalGLOBAL, D1!Folio)
             Else
                '----- Obtengo ABONITOS Aplicados en ADJUDICADAS
                VAbonitos = DameAbonitosAplicadosAdjudicados(NoSucursalGLOBAL, D1!Folio)
             End If
             '----- Sumarizo por Tipo de Sistema de PRESTAMO
             If D1!TipoPrestamo = "PF" Then
                '----- P A G O S
                VPrestamoPF = VPrestamoPF + D1!ValorPrestamo
                VComisionPF = VComisionPF + D1!ValorComision
                VBonificacionPF = VBonificacionPF + VBonificaciones + VAbonitos
                VPrecioBoletaPF = VPrecioBoletaPF + VPrecioBoleta
                VDiferenciaPF = VDiferenciaPF + (VPrecioBoleta - (D1!ValorPrestamo + D1!ValorComision - VBonificaciones - VAbonitos))
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VPrestamoTR = VPrestamoTR + D1!ValorPrestamo
                VComisionTR = VComisionTR + D1!ValorComision
                VBonificacionTR = VBonificacionTR + VBonificaciones + VAbonitos
                VPrecioBoletaTR = VPrecioBoletaTR + VPrecioBoleta
                VDiferenciaTR = VDiferenciaTR + (VPrecioBoleta - (D1!ValorPrestamo + D1!ValorComision - VBonificaciones - VAbonitos))
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo = 1 Then
                '----- C O M P R A S
                VPrestamoCOM = VPrestamoCOM + D1!ValorPrestamo
                VComisionCOM = VComisionCOM + D1!ValorComision
                VBonificacionCOM = VBonificacionCOM + VBonificaciones + VAbonitos
                VPrecioBoletaCOM = VPrecioBoletaCOM + VPrecioBoleta
                VDiferenciaCOM = VDiferenciaCOM + (VPrecioBoleta - (D1!ValorPrestamo + D1!ValorComision - VBonificaciones - VAbonitos))
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO AdjudicacionesExtemporaneasBUFFER(Fecha, DFecha, Folio, Descripcion, Prestamo, Comision, Bonificaciones, PrecioBoleta, FolioAdjudicacion) " & _
                   "VALUES('" & D1!ValorFecha & "', '" & VFecha & "', " & D1!Folio & ", '" & VDescripcion & "', " & D1!ValorPrestamo & ", " & D1!ValorComision & ", " & _
                   VBonificaciones + VAbonitos & ", " & VPrecioBoleta & ", " & VFolioAdjudicacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       '----- Inserto Valores Acumulados
       SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
       Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09, FValor11, FValor12, FValor13, FValor14, FValor15, FValor16, FValor17, FValor18, FValor19, FValor20, FValor21, FValor22, FValor23, FValor24, FValor25, FValor26, FValor27, FValor28, FValor29, FValor30) " & _
             "VALUES(" & VPrestamoPF & ", " & VComisionPF & ", " & VBonificacionPF & ", " & VPrestamoTR & ", " & VComisionTR & ", " & VBonificacionTR & ", " & VPrestamoCOM & ", " & VComisionCOM & ", " & VBonificacionCOM & ", " & _
             VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & _
             VPrecioBoletaPF & ", " & VPrecioBoletaTR & ", " & VPrecioBoletaCOM & ", " & VDiferenciaPF & ", " & VDiferenciaTR & ", " & VDiferenciaCOM & ")"
       SBUFFER.Execute (Sql)
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM AdjudicacionesExtemporaneasBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Boletas Adjudicadas y Extemporáneas con Precios de Venta
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 10
       If TipoReporte.Text = "ADJUDICACIONES ORO" Then
          VCRReporte = "Sicae0208020206-01.RPT"
          VNombreReporte = "BOLETAS ADJUDICADAS CON PRECIO DE VENTA"
       Else
          VCRReporte = "Sicae0208020206-02.RPT"
          VNombreReporte = "BOLETAS EXTEMPORANEAS CON PRECIO DE VENTA"
       End If
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = VNombreReporte
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "Categoria": CRParametros(9) = TipoReporte.Text
       TCRParametros(10) = "TipoSistema": CRParametros(10) = TipoSistema.Text
       For I = 1 To 13
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
       Next I
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: " & VNombreReporte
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
    TipoReporte.Enabled = True
    TipoSistema.Enabled = True
    Campo(0).Enabled = True
    Campo(1).Enabled = True
    Campo(2).Enabled = True
    Campo(3).Enabled = True
    Campo(4).Enabled = True
    Campo(5).Enabled = True
    Campo(6).Enabled = True
    Campo(7).Enabled = True
    Campo(8).Enabled = True
    Campo(9).Enabled = True
    Campo(10).Enabled = True
    Campo(11).Enabled = True
    Campo(12).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub TipoReporte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoReporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    DValores(8) = "LEY 500:"
    DValores(9) = "LEY 720:"
    DValores(10) = "LEY 900:"
    DValores(11) = "LEY 925:"
    DValores(12) = "LEY 999:"
    DValores(13) = "JOYERIA 925:"
End Sub
