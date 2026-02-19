VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaListadoPrestamos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Listado de Préstamos"
   ClientHeight    =   3090
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9330
   Icon            =   "SisCasaEmpeño0208020307.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Datos 
      Height          =   1815
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   9255
      Begin VB.ComboBox Estatus 
         Height          =   315
         Left            =   1260
         TabIndex        =   6
         Top             =   1320
         Width           =   5655
      End
      Begin VB.ComboBox Periodo 
         Height          =   315
         Left            =   1260
         TabIndex        =   5
         Top             =   960
         Width           =   5655
      End
      Begin VB.ComboBox TipoSistema 
         Height          =   315
         Left            =   1260
         TabIndex        =   4
         Top             =   600
         Width           =   5655
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño0208020307.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5220
         Picture         =   "SisCasaEmpeño0208020307.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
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
         Top             =   240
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
         Top             =   240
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
         Caption         =   "Estatus:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   1380
         Width           =   1515
      End
      Begin VB.Label Label6 
         Caption         =   "Períodos:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1020
         Width           =   1515
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo Sistema:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   660
         Width           =   1515
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "A Fecha:"
         Height          =   195
         Left            =   3180
         TabIndex        =   10
         Top             =   300
         Width           =   1455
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
      ScaleWidth      =   9195
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2760
      Width           =   9255
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9330
      _ExtentX        =   16457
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
            Caption         =   "          F9 Salir           "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   3360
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
            Picture         =   "SisCasaEmpeño0208020307.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020307.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaListadoPrestamos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaListadoPrestamos
'   ARCHIVO     : SisCasaEmpeño0208020307.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: LISTADO DE PRESTAMOS PARA AUDITORIA
'   FECHA INICIO: 31-OCT-2011
'   FECHA U.MOD.: 31-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCapital As Double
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
Private Sub Estatus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Estatus_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    '----- Cargo Tipo de Sistema
    TipoSistema.AddItem "TRADICIONAL"
    TipoSistema.AddItem "PAGOS"
    TipoSistema.ListIndex = 0
    '----- Cargo Estatus Boletas
    CargoEstatusBoletas
    '----- Cargo Periodos
    CargaPeriodos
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
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    TipoSistema.Enabled = False
    Periodo.Enabled = False
    Estatus.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    '----- Inicializo Valores
    Sql1 = "": Sql2 = ""
    Screen.MousePointer = 11
    '----- Determino Filtro de Estatus
    If TipoSistema.Text = "TRADICIONAL" Then
       '----- Tradicional
       If Estatus.Text = "VIGENTES" Then
          Sql1 = " AND Estatus = 'PE' "
       End If
       If Estatus.Text = "REFRENDADAS" Then
          Sql1 = " AND Estatus = 'RE' "
       End If
       If Estatus.Text = "LIQUIDADAS" Then
          Sql1 = " AND Estatus = 'LI' "
       End If
       If Estatus.Text = "ABONO A CAPITAL" Then
          Sql1 = " AND Estatus = 'AC' "
       End If
       If Estatus.Text = "CAMBIATE A PAGOS" Then
          Sql1 = " AND Estatus = 'CF' "
       End If
       If Estatus.Text = "ADJUDICADAS" Then
          Sql1 = " AND Estatus = 'EN' "
       End If
       If Estatus.Text = "CANCELADAS" Then
          Sql1 = " AND Estatus = 'CA' "
       End If
       If Estatus.Text = "TODOS" Then
          Sql1 = " AND Estatus IN ('EN','LI','PE','RE','AC','CF','CA') "
       End If
    Else
       '----- Pagos
       If Estatus.Text = "VIGENTES" Then
          Sql1 = " AND Estatus = 'PE' "
       End If
       If Estatus.Text = "LIQUIDADAS NORMALMENTE" Then
          Sql1 = " AND Estatus = 'FI' "
       End If
       If Estatus.Text = "LIQUIDADAS POR REESTRUCTURA DE PRESTAMO" Then
          Sql1 = " AND Estatus = 'FR' "
       End If
       If Estatus.Text = "LIQUIDADAS TOTALMENTE" Then
          Sql1 = " AND Estatus = 'FA' "
       End If
       If Estatus.Text = "LIQUIDADAS POR CAMBIO A TRADICIONAL" Then
          Sql1 = " AND Estatus = 'FC' "
       End If
       If Estatus.Text = "ADJUDICADAS" Then
          Sql1 = " AND Estatus = 'EN' "
       End If
       If Estatus.Text = "CANCELADAS" Then
          Sql1 = " AND Estatus = 'CA' "
       End If
       If Estatus.Text = "CANCELADAS POR ASIGNACION DE NUEVO FOLIO" Then
          Sql1 = " AND Estatus = 'CN' "
       End If
       If Estatus.Text = "CANCELADAS POR INCREMENTO DE FOLIO" Then
          Sql1 = " AND Estatus = 'CI' "
       End If
       If Estatus.Text = "CANCELADAS VIRTUALMENTE" Then
          Sql1 = " AND Estatus = 'CV' "
       End If
       If Estatus.Text = "TODOS" Then
          Sql1 = " AND Estatus IN ('PE','FI','FR','FA','FC','EN','CA','CN','CI','CV') "
       End If
    End If
    '----- Determino Período
    If Periodo.Text <> "TODOS" Then
       Sql2 = " AND Periodo = " & Val(Left(Periodo.Text, 2)) & " "
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReportePrestamosMayoresBUFFER")
    '*********************************************
    '*                                           *
    '*     Selecciono Datos de Boletas PAGOS     *
    '*                                           *
    '*********************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente " & _
          "FROM SICAEBoletas " & _
          "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
          "WHERE SICAEBoletas.TipoPrestamo = '" & IIf(TipoSistema.Text = "TRADICIONAL", "TR", "PF") & "' AND " & _
               "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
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
           UpdateStatus NARANJA, "LISTADO DE PRESTAMOS AUDITORIA  " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Obtengo Pagos Hechos
           CapitalPASO = 0: InteresPASO = 0
           VCapital = DamePagoCompleto(D1!NoSucursal, D1!Folio)
           '----- Inserto Datos en Buffer de Impresión
           Sql = "INSERT INTO ReportePrestamosMayoresBUFFER(Folio, Cliente, FechaBoleta, Usuario, Estatus, Capital, Comision, Total, NoCategoria, Categoria, CapitalRecuperado, ComisionRecuperada) " & _
                 "VALUES(" & D1!Folio & ", '" & D1!NombreCliente & "', '" & Format(Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"), ">") & "', '" & DameUsuario(D1!NoUsuario) & "', '" & D1!Estatus & "', " & D1!Prestamo & ", " & D1!Interes & ", " & D1!Prestamo + D1!Interes & ", " & D1!NoCategoria & ", '" & DameNombreCategoria(D1!NoCategoria) & "', " & VCapital & ", " & InteresPASO & ")"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    Screen.MousePointer = 0
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReportePrestamosMayoresBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       TipoSistema.Enabled = True
       Periodo.Enabled = True
       Estatus.Enabled = True
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Listado de Préstamos para Auditoría
    SCROrden = 0
    VCRParametros = 12
    VCRReporte = "Sicae0208020307.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "LISTADO DE PRESTAMOS PARA AUDITORIA"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaInicial": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "FechaFinal": CRParametros(9) = Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(10) = "TipoSistema": CRParametros(10) = TipoSistema.Text
    TCRParametros(11) = "Periodo": CRParametros(11) = Periodo.Text
    TCRParametros(12) = "Estatus": CRParametros(12) = Estatus.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: LISTADO DE PRESTAMOS PARA AUDITORIA"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    TipoSistema.Enabled = True
    Periodo.Enabled = True
    Estatus.Enabled = True
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Periodo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Periodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoSistema_Click()
    CargoEstatusBoletas
    CargaPeriodos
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
Private Sub CargoEstatusBoletas()
    '----- Cargo los diferentes Estatus de las Boletas
    If TipoSistema.Text = "TRADICIONAL" Then
       Estatus.Clear
       Estatus.AddItem "TODAS"
       Estatus.AddItem "VIGENTES"
       Estatus.AddItem "REFRENDADAS"
       Estatus.AddItem "LIQUIDADAS"
       Estatus.AddItem "ABONO A CAPITAL"
       Estatus.AddItem "CAMBIATE A PAGOS"
       Estatus.AddItem "ADJUDICADAS"
       Estatus.AddItem "CANCELADAS"
    Else
       Estatus.Clear
       Estatus.AddItem "TODAS"
       Estatus.AddItem "VIGENTES"
       Estatus.AddItem "LIQUIDADAS NORMALMENTE"
       Estatus.AddItem "LIQUIDADAS POR REESTRUCTURA DE PRESTAMO"
       Estatus.AddItem "LIQUIDADAS TOTALMENTE"
       Estatus.AddItem "LIQUIDADAS POR CAMBIO A TRADICIONAL"
       Estatus.AddItem "ADJUDICADAS"
       Estatus.AddItem "CANCELADAS"
       Estatus.AddItem "CANCELADAS POR ASIGNACION DE NUEVO FOLIO"
       Estatus.AddItem "CANCELADAS POR INCREMENTO DE FOLIO"
       Estatus.AddItem "CANCELADAS VIRTUALMENTE"
    End If
    Estatus.ListIndex = 0
End Sub
Private Sub CargaPeriodos()
    '----- Cargo Períodos
    If TipoSistema.Text = "TRADICIONAL" Then
       Periodo.Clear
       Periodo.AddItem "TODOS"
       Periodo.AddItem "30 DIAS"
       Periodo.AddItem "15 DIAS"
       Periodo.AddItem "07 DIAS"
       Periodo.AddItem "01 DIA"
    Else
       Periodo.Clear
       Periodo.AddItem "TODOS"
       Periodo.AddItem "03 MESES"
       Periodo.AddItem "04 MESES"
       Periodo.AddItem "05 MESES"
       Periodo.AddItem "06 MESES"
       Periodo.AddItem "07 MESES"
       Periodo.AddItem "08 MESES"
       Periodo.AddItem "09 MESES"
       Periodo.AddItem "10 MESES"
       Periodo.AddItem "11 MESES"
       Periodo.AddItem "12 MESES"
    End If
    Periodo.ListIndex = 0
End Sub

