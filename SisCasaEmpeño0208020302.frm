VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaHistorialCliente 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Historial del Cliente"
   ClientHeight    =   2700
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8625
   Icon            =   "SisCasaEmpeño0208020302.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   8625
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Datos 
      Height          =   1395
      Left            =   60
      TabIndex        =   8
      Top             =   900
      Width           =   8535
      Begin VB.ComboBox Boletas 
         Height          =   315
         Left            =   960
         TabIndex        =   5
         Top             =   960
         Width           =   7455
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2220
         Picture         =   "SisCasaEmpeño0208020302.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   600
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   4680
         Picture         =   "SisCasaEmpeño0208020302.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   600
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   0
         Top             =   240
         Width           =   7455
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
         Left            =   960
         TabIndex        =   1
         Top             =   600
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
         Left            =   3420
         TabIndex        =   3
         Top             =   600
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
         Caption         =   "Boletas:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1020
         Width           =   1515
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "A Fecha:"
         Height          =   195
         Left            =   2640
         TabIndex        =   10
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Cliente:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   300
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
      Height          =   315
      Left            =   60
      ScaleHeight     =   255
      ScaleWidth      =   8475
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   2340
      Width           =   8535
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   8625
      _ExtentX        =   15214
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
            Caption         =   "           F9 Salir           "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   3120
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
            Picture         =   "SisCasaEmpeño0208020302.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020302.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaHistorialCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaHistorialCliente
'   ARCHIVO     : SisCasaEmpeño0208020302.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: HISTORIAL DEL CLIENTE
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 31-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VPaso As String
Dim FMov As String
Dim VTipoPrestamo As String
Private Sub Boletas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Boletas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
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
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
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
    Campo(0).MaxLength = 60
    '----- Cargo Estatus Boletas
    CargoEstatusBoletas
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Valido Nombre del Cliente
    If Vacio(Campo(0).Text) = "S" Then
       MensajeError "Nombre de Cliente Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Campo(0).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Boletas.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    DoEvents
    Campo(0).BackColor = WHITE
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    '----- Determino Filtros
    Sql1 = ""
    If Boletas.Text = "VIGENTES" Then
       Sql1 = " AND Estatus = 'PE' "
    End If
    If Boletas.Text = "REFRENDADAS" Then
       Sql1 = " AND Estatus = 'RE' "
    End If
    If Boletas.Text = "LIQUIDADAS" Then
       Sql1 = " AND Estatus = 'LI' "
    End If
    If Boletas.Text = "ABONO A CAPITAL" Then
       Sql1 = " AND Estatus = 'AC' "
    End If
    If Boletas.Text = "CAMBIATE A PAGOS" Then
       Sql1 = " AND Estatus = 'CF' "
    End If
    If Boletas.Text = "ADJUDICADAS" Then
       Sql1 = " AND Estatus = 'EN' "
    End If
    If Boletas.Text = "CANCELADAS" Then
       Sql1 = " AND Estatus = 'CA' "
    End If
    If Boletas.Text = "LIQUIDADAS NORMALMENTE" Then
       Sql1 = " AND Estatus = 'FI' "
    End If
    If Boletas.Text = "LIQUIDADAS POR REESTRUCTURA PRESTAMO" Then
       Sql1 = " AND Estatus = 'FR' "
    End If
    If Boletas.Text = "LIQUIDADAS TOTALMENTE" Then
       Sql1 = " AND Estatus = 'FA' "
    End If
    If Boletas.Text = "LIQUIDADAS POR CAMBIO A TRADICIONAL" Then
       Sql1 = " AND Estatus = 'FC' "
    End If
    If Boletas.Text = "CANCELADAS POR ASIGNACION DE NUEVO FOLIO" Then
       Sql1 = " AND Estatus = 'CN' "
    End If
    If Boletas.Text = "CANCELADAS POR INCREMENTO DE FOLIO" Then
       Sql1 = " AND Estatus = 'CI' "
    End If
    If Boletas.Text = "CANCELADAS VIRTUALMENTE" Then
       Sql1 = " AND Estatus = 'CV' "
    End If
    If Boletas.Text = "TODAS" Then
       Sql1 = " AND Estatus IN ('RE','LI','AC','CF','PE','FI','FR','FA','FC','EN','CA','CN','CI','CV') "
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteHistoriaClienteBUFFER")
    VTipoPrestamo = "TR"
    '------ Selecciono Datos de Boletas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente " & _
          "FROM SICAEBoletas " & _
          "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
          "WHERE SICAEBoletas.TipoPrestamo = '" & VTipoPrestamo & "' AND " & _
                "SICAECatalogoClientes.NombreCliente = '" & Trim(Campo(0).Text) & "' AND " & _
               "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & " " & _
                "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Avance.Visible = True
       Avance.Cls
       Contador = 0
       For I = 1 To Registros
           '----- Despliego Línea de Avance
           Contador = Contador + 1
           UpdateStatus NARANJA, "HISTORIAL DEL CLIENTE  " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Determino Fecha Movimiento
           FMov = " "
           '----- Quito Line Feed
           VPaso = DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio)
           '----- Grabo Buffer de Impresión
           Sql = "INSERT INTO ReporteHistoriaClienteBUFFER(Folio, Refrendos, Fecha, Descripcion, Prestamo, Interes, Total, Estatus, FechaVencimiento, FechaMovimiento) " & _
                 "VALUES(" & D1!Folio & ", 0, '" & Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy") & "', '" & VPaso & "', " & D1!Prestamo & ", " & D1!Interes & ", " & D1!Prestamo + D1!Interes & ", '" & D1!Estatus & "', '" & FMov & "', ' ')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    Screen.MousePointer = 0
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteHistoriaClienteBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Campo(0).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Boletas.Enabled = True
       Campo(0).SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Historia del Cliente
    SCRParametro = "": SCROrden = 0
    VCRParametros = 11
    VCRReporte = "Sicae0208020302.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "HISTORIAL DEL CLIENTE"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaInicial": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "FechaFinal": CRParametros(9) = Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(10) = "Cliente": CRParametros(10) = Trim(Campo(0).Text)
    TCRParametros(11) = "Boletas": CRParametros(11) = Boletas.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: HISTORIAL DEL CLIENTE"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Campo(0).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Boletas.Enabled = True
    Campo(0).SetFocus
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
Private Sub CargoEstatusBoletas()
    '----- Cargo los diferentes Estatus de las Boletas
    Boletas.Clear
    Boletas.AddItem "TODAS"
    Boletas.AddItem "VIGENTES"
    Boletas.AddItem "REFRENDADAS"
    Boletas.AddItem "ABONO A CAPITAL"
    Boletas.AddItem "CAMBIO A PAGOS"
    Boletas.AddItem "LIQUIDADAS"
    Boletas.AddItem "ADJUDICADAS"
    Boletas.AddItem "CANCELADAS"
    Boletas.AddItem "LIQUIDADAS NORMALMENTE"
    Boletas.AddItem "LIQUIDADAS POR REESTRUCTURA PRESTAMO"
    Boletas.AddItem "LIQUIDADAS TOTALMENTE"
    Boletas.AddItem "LIQUIDADAS POR CAMBIO A TRADICIONAL"
    Boletas.AddItem "CANCELADAS POR ASIGNACION DE NUEVO FOLIO"
    Boletas.AddItem "CANCELADAS POR INCREMENTO DE FOLIO"
    Boletas.AddItem "CANCELADAS VIRTUALMENTE"
    Boletas.ListIndex = 0
End Sub
