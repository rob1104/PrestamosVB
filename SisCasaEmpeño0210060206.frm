VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesOperativosEntradasInventario 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Entradas a Inventario"
   ClientHeight    =   2175
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8430
   Icon            =   "SisCasaEmpeño0210060206.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   8295
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   4800
         Picture         =   "SisCasaEmpeño0210060206.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2280
         Picture         =   "SisCasaEmpeño0210060206.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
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
         Left            =   1020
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
         Left            =   3540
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
      Begin VB.Label Label5 
         Caption         =   "A Fecha:"
         Height          =   195
         Index           =   1
         Left            =   2760
         TabIndex        =   8
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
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
      ScaleWidth      =   8235
      TabIndex        =   5
      Top             =   1740
      Width           =   8295
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8430
      _ExtentX        =   14870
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
      Left            =   60
      Top             =   2340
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
            Picture         =   "SisCasaEmpeño0210060206.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060206.frx":34DA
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
Attribute VB_Name = "MEReportesOperativosEntradasInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'**************************************************************************************************
'
'   FORMA       : MEReportesOperativosEntradasInventario
'   ARCHIVO     : SisCasaEmpeño0210060206.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: LISTADO DE ENTRADAS A INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*************************************************************************************************
Option Explicit
Dim VSalidas As Double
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
    Screen.MousePointer = 11
    '----- Inicializo Fecha
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Rango de Fechas
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fecha Inválido !!!!"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Frame1.Enabled = False
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM EntradasInventarioBUFFER")
    '----- Selecciono Datos de Ordenes de Entrada
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosInventarioGeneral.NoMovimiento, SICAEMovimientosInventarioGeneral.QuienRecibe, SICAEMovimientosInventarioGeneral.QuienEntrega, SICAEMovimientosInventarioGeneral.Observacion, " & _
                 "SICAEMovimientosInventarioGeneral.TipoMovimiento, SICAEMovimientosInventarioGeneral.FechaMovimiento, SICAEMovimientosInventarioGeneral.NoSalidaInventario, SICAEMovimientosInventarioDetalle.NoClasificacion, " & _
                 "SICAEMovimientosInventarioDetalle.NoSubClasificacion, SICAEMovimientosInventarioDetalle.NoCodigo, SICAECatalogoProductos.Descripcion, SICAEMovimientosInventarioDetalle.Cantidad, SICAEMovimientosInventarioDetalle.Costo, " & _
                 "SICAEMovimientosInventarioDetalle.Precio, SICAEMovimientosInventarioGeneral.NoEmpresa, SICAECatalogoEmpresas.NombreEmpresa " & _
          "FROM ((SICAEMovimientosInventarioGeneral " & _
          "INNER JOIN SICAEMovimientosInventarioDetalle ON (SICAEMovimientosInventarioGeneral.TipoMovimiento = SICAEMovimientosInventarioDetalle.TipoMovimiento) AND " & _
                                                          "(SICAEMovimientosInventarioGeneral.NoMovimiento = SICAEMovimientosInventarioDetalle.NoMovimiento)) " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEMovimientosInventarioDetalle.NoCodigo = SICAECatalogoProductos.NoCodigo) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoClasificacion = SICAECatalogoProductos.NoClasificacion)) " & _
          "INNER JOIN SICAECatalogoEmpresas ON (SICAEMovimientosInventarioGeneral.NoEmpresa = SICAECatalogoEmpresas.NoEmpresa) " & _
          "WHERE SICAEMovimientosInventarioGeneral.TipoMovimiento = 'E' AND " & _
                "SICAEMovimientosInventarioGeneral.Estatus = 'A' AND " & _
               "(SICAEMovimientosInventarioGeneral.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosInventarioGeneral.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
          "ORDER BY SICAEMovimientosInventarioGeneral.NoMovimiento"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Avance.Cls
       Contador = 0
       For I = 1 To Registros
           '----- Despliego Línea de Avance
           Contador = Contador + 1
           UpdateStatus NARANJA, "ENTRADAS A INVENTARIO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO EntradasInventarioBUFFER(NoMovimiento, QuienRecibe, QuienEntrega, Observacion, TipoMovimiento, FechaMovimiento, NoSalidaInventario, NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, Cantidad, Costo, Precio, NoEmpresa, NombreEmpresa) " & _
                 "VALUES(" & D1!NoMovimiento & ", '" & D1!QuienRecibe & "', '" & D1!QuienEntrega & "', '" & D1!Observacion & "', '" & D1!TipoMovimiento & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd/mmm/yyyy") & "', '" & _
                 D1!NoSalidaInventario & "', " & D1!NoClasificacion & ", " & D1!NoSubClasificacion & ", " & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!Cantidad & ", " & D1!Costo & ", " & D1!Precio & ", " & D1!NoEmpresa & ", '" & D1!NombreEMPRESA & "')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM EntradasInventarioBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Frame1.Enabled = True
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Impresión de Listado de Entradas a Inventario
    SCRParametro = "": SCROrden = 0
    VCRParametros = 7
    VCRReporte = "Sicae0210060206.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "LISTADO DE ENTRADAS A INVENTARIO"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: LISTADO DE ENTRADAS A INVENTARIO"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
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
