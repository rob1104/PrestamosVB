VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MJReportesVentasVendedor 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Reportes: Ventas: Ventas por Vendedor"
   ClientHeight    =   2610
   ClientLeft      =   2580
   ClientTop       =   1050
   ClientWidth     =   8445
   Icon            =   "SisCasaEmpeño0209020102.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   8445
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   8355
      Begin SicaeMATAMOROS.AutoCompleteCombo Vendedor 
         Height          =   315
         Left            =   1320
         TabIndex        =   6
         Top             =   660
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.CheckBox Acumulado 
         Caption         =   "Acumulado"
         Height          =   195
         Left            =   7080
         TabIndex        =   5
         Top             =   360
         Width           =   1155
      End
      Begin VB.CheckBox Brillanteria 
         Caption         =   "Brillanteria"
         Height          =   195
         Left            =   5880
         TabIndex        =   4
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5340
         Picture         =   "SisCasaEmpeño0209020102.frx":030A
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
         Left            =   2580
         Picture         =   "SisCasaEmpeño0209020102.frx":0614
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
         Left            =   1320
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
         Left            =   4080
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
         Left            =   3120
         TabIndex        =   12
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1515
      End
      Begin VB.Label Label6 
         Caption         =   "Vendedor:"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   720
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
      ScaleWidth      =   8235
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2160
      Width           =   8295
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   8445
      _ExtentX        =   14896
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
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
      Top             =   2820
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
            Picture         =   "SisCasaEmpeño0209020102.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020102.frx":34DA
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
Attribute VB_Name = "MJReportesVentasVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJReportesVentasVendedor
'   ARCHIVO     : SisCasaEmpeño0209020101.frm
'   FUNCION     : OPCIONES: JOYERIA: REPORTES: VENTAS: VENTAS POR VENDEDOR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VImporte As Double
Dim VFecha As String
Dim VFechaOrden As String
Dim SWInserta As Boolean
Private Sub Acumulado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Brillanteria_KeyPress(KeyAscii As Integer)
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
    '----- Cargo Vendedores
    CargaVendedores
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
    CatFechas(1).Enabled = False
    Vendedor.Enabled = False
    Brillanteria.Enabled = False
    Acumulado.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM VentasVendedorBUFFER")
    '----- Selecciono Datos
    Set D1 = New ADODB.Recordset
    If Vendedor.Text = "TODOS" Then
       '----- Todos los Vendedores
       Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
             "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
             "Estatus IN ('A','E') " & _
             "ORDER BY FolioRemision"
    Else
       '----- Un Vendedor en Específico
       Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
             "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
             "Estatus IN ('A','E') AND " & _
             "NoVendedor = " & DameNumeroVendedor(Vendedor.Text) & " ORDER BY FolioRemision"
    End If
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
             UpdateStatus NARANJA, "VENTAS POR VENDEDOR  ", Avance, Contador / Registros, True
             '----- Obtengo Pagos
             VImporte = 0
             If D1!TipoVenta = "T" Then
                '----- Venta Total
                VImporte = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
             Else
                '----- Pago, Separado o Liquidación de Separado
                Set D2 = New ADODB.Recordset
                Sql = "SELECT Sum(Importe) AS SImporte FROM SICAEVentasJoyeriaDetalle " & _
                      "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                      "FolioRemision = " & D1!FolioRemision
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   VImporte = IIf(IsNull(D2!SImporte), 0, D2!SImporte)
                End If
             End If
             '----- Formateo Fecha de Movimiento
             If Acumulado.Value = 0 Then
                VFecha = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
                VFechaOrden = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             Else
                VFecha = "ACUMULADO"
                VFechaOrden = "ACUM"
             End If
             '----- Valido si es Brillanteria
             If Brillanteria.Value = 0 Then
                SWInserta = True
             Else
                If EsNotaConBrillanteria(NoSucursalGLOBAL, D1!FolioRemision) = "S" Then
                   SWInserta = True
                Else
                   SWInserta = False
                End If
             End If
             '----- Inserto Datos en Buffer
             If SWInserta = True Then
                '----- Valido si ya existe el Vendedor
                Set D3 = New ADODB.Recordset
                Sql = "SELECT * FROM VentasVendedorBUFFER " & _
                      "WHERE NoVendedor = " & D1!NoVendedor & " AND " & _
                            "FechaOrden = '" & VFechaOrden & "'"
                D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                If Datavacio(D3, "") = True Then
                   '----- Inserto Datos en Buffer de Impresión por Primera Vez
                   Sql = "INSERT INTO VentasVendedorBUFFER(Fecha, FechaOrden, NoVendedor, NombreVendedor, Notas, Importe) " & _
                         "VALUES('" & VFecha & "', '" & VFechaOrden & "', " & D1!NoVendedor & ", '" & DameNombreVendedor(D1!NoVendedor) & "', 1, " & VImporte & ")"
                Else
                   '----- Incremento Notas e Importe
                   Sql = "UPDATE VentasVendedorBUFFER SET Notas = Notas + 1, Importe = Importe + " & VImporte & " " & _
                         "WHERE NoVendedor = " & D1!NoVendedor & " AND " & _
                               "FechaOrden = '" & VFechaOrden & "'"
                End If
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Avance.Cls
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM VentasVendedorBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Brillanteria.Enabled = True
       Acumulado.Enabled = True
       Vendedor.Enabled = True
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte de Ventas de Joyería por Vendedor
    SCRParametro = "": SCROrden = 0
    VCRParametros = 10
    VCRReporte = "Sicae0209020102.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "VENTAS DE JOYERIA POR VENDEDOR"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "Vendedor": CRParametros(9) = Vendedor.Text
    TCRParametros(10) = "Brillanteria": CRParametros(10) = IIf(Brillanteria.Value = 1, "B R I L L A N T E R I A", "")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - JOYERIA - REPORTE: VENTAS DE JOYERIA POR VENDEDOR"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Brillanteria.Enabled = True
    Acumulado.Enabled = True
    Vendedor.Enabled = True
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
Private Sub Vendedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Vendedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub CargaVendedores()
    '----- Cargo Vendedores
    Sql = "SELECT * FROM SICAECatalogoVendedores ORDER BY NombreVendedor"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Vendedor.Clear
       Vendedor.AddItem "TODOS"
       While Not D1.EOF
             '----- Agrego Vendedor
             Vendedor.AddItem Trim(D1!NombreVendedor)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Vendedor.ListIndex = 0
    End If
End Sub
