VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MEReportesOperativosListadoSeparados 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Listado de Separados"
   ClientHeight    =   2115
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8565
   Icon            =   "SisCasaEmpeño0210060211.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   8565
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   8475
      Begin VB.ComboBox Pagado 
         Height          =   315
         Left            =   5520
         TabIndex        =   1
         Top             =   300
         Width           =   2835
      End
      Begin VB.ComboBox TipoReporte 
         Height          =   315
         Left            =   1560
         TabIndex        =   0
         Top             =   300
         Width           =   3795
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo de Reporte:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   360
         Width           =   2475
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
      ScaleWidth      =   8415
      TabIndex        =   3
      Top             =   1740
      Width           =   8475
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8565
      _ExtentX        =   15108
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
      Left            =   180
      Top             =   2280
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
            Picture         =   "SisCasaEmpeño0210060211.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060211.frx":2EC6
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
Attribute VB_Name = "MEReportesOperativosListadoSeparados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesOperativosListadoSeparados
'   ARCHIVO     : SisCasaEmpeño0210060211.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: LISTADO DE SEPARADOS
'   FECHA INICIO: 22-JUN-2011
'   FECHA U.MOD.: 20-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFechaSeparado As String
Dim VFechaPago As String
Dim VDias As Integer
Private Sub Form_Load()
    '----- Cargo Tipos de Reportes
    TipoReporte.AddItem "CODIGO PRODUCTO"
    TipoReporte.AddItem "CLIENTE"
    TipoReporte.ListIndex = 0
    '----- Cargo Pagado
    Pagado.AddItem "NO PAGADOS"
    Pagado.AddItem "PAGADOS"
    Pagado.ListIndex = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    TipoReporte.Enabled = False
    Pagado.Enabled = False
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteSeparadosBUFFER")
    '----- Selecciono Solo los SEPARADOS
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Estatus IN ('A','E') AND " & _
                                                             "TipoVenta = 'S' AND " & _
                                                             "EstatusPago = '" & IIf(Pagado.Text = "PAGADOS", "S", "N") & "' " & _
                                                             "ORDER BY FolioRemision"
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
           UpdateStatus NARANJA, "LISTADO DE SEPARADOS   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Obtengo Fecha de Separado
           VFechaSeparado = Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4)
           '----- Obtengo Ultima Fecha de Pago
           VFechaPago = DameUltimaFechaPagoELECTRONICOS(NoSucursalGLOBAL, D1!FolioRemision)
           '----- Calculo Días Transcurridos
           VDias = 0
           If VFechaPago <> "No Pagos" Then
              VDias = CDate(FechaSISTEMA) - CDate(VFechaSeparado)
           End If
           '----- Valido Tipo de Reporte
           If TipoReporte.Text = "CLIENTE" Then
              '----- Inserto Datos en Buffer
              Sql = "INSERT INTO ReporteSeparadosBUFFER(FolioRemision, Descripcion, FechaSeparado, FechaPago, Dias) " & _
                    "VALUES(" & D1!FolioRemision & ", '" & D1!Cliente & "', '" & Format(VFechaSeparado, "dd-mmm-yyyy") & "', '" & _
                    Format(VFechaPago, "dd-mmm-yyyy") & "', " & VDias & ")"
              SBUFFER.Execute (Sql)
           Else
              '----- Obtengo todos los Aparatos Separados
              Set D2 = New ADODB.Recordset
              Sql = "SELECT * FROM SICAEVentasElectronicosDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "FolioRemision = " & D1!FolioRemision
              D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D2, "") = False Then
                 While Not D2.EOF
                       '----- Inserto Datos en Buffer
                       Sql = "INSERT INTO ReporteSeparadosBUFFER(FolioRemision, NoClasificacion, NombreClasificacion, NoSubClasificacion, NombreSubClasificacion, NoCodigo, Descripcion, FechaSeparado, FechaPago, Dias) " & _
                             "VALUES(" & D1!FolioRemision & ", " & D2!NoClasificacion & ", '" & DameDescripcionClasificacion(D2!NoClasificacion) & "', " & D2!NoSubClasificacion & ", '" & _
                             DameDescripcionSubClasificacion(D2!NoClasificacion, D2!NoSubClasificacion) & "', " & D2!NoCodigo & ", '" & DameDescripcionProducto(D2!NoCodigo, D2!NoClasificacion, D2!NoSubClasificacion) & "', '" & _
                             Format(VFechaSeparado, "dd-mmm-yyyy") & "', '" & Format(VFechaPago, "dd-mmm-yyyy") & "', " & VDias & ")"
                       SBUFFER.Execute (Sql)
                       '----- Siguiente Registro
                       D2.MoveNext
                 Wend
              End If
           End If
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteSeparadosBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       TipoReporte.Enabled = True
       Pagado.Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       TipoReporte.SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Lisatado de Separados
    SCROrden = 0
    SCRParametro = ""
    VCRParametros = 9
    If TipoReporte.Text = "CODIGO PRODUCTO" Then
       VCRReporte = "Sicae0210060211-01.RPT"
    Else
       VCRReporte = "Sicae0210060211-02.RPT"
    End If
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "LISTADO DE SEPARADOS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "TipoReporte": CRParametros(8) = TipoReporte.Text
    TCRParametros(9) = "Pagado": CRParametros(9) = Pagado.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: LISTADO DE SEPARADOS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    TipoReporte.Enabled = True
    Pagado.Enabled = True
    TipoReporte.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Pagado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Pagado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       TipoReporte.SetFocus
    Else
       KeyAscii = 0
    End If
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
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
