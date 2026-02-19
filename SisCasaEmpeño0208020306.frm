VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaTasaPreferencial 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Tasa Preferencial"
   ClientHeight    =   2700
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10665
   Icon            =   "SisCasaEmpeño0208020306.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   10665
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Datos 
      Height          =   1395
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   10575
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   1380
         TabIndex        =   7
         Top             =   960
         Width           =   9075
      End
      Begin VB.ComboBox Boletas 
         Height          =   315
         Left            =   4140
         TabIndex        =   6
         Top             =   600
         Width           =   6315
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Left            =   1380
         TabIndex        =   5
         Top             =   600
         Width           =   1995
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   4200
         Picture         =   "SisCasaEmpeño0208020306.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   6600
         Picture         =   "SisCasaEmpeño0208020306.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   0
         Top             =   240
         Width           =   675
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
         Left            =   3000
         TabIndex        =   1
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
         Left            =   5400
         TabIndex        =   3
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
      Begin VB.Label Label6 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   1020
         Width           =   1515
      End
      Begin VB.Label Label4 
         Caption         =   "Boletas:"
         Height          =   195
         Left            =   3480
         TabIndex        =   15
         Top             =   660
         Width           =   1515
      End
      Begin VB.Label Label3 
         Caption         =   "Tipo de Sistema:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   660
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Left            =   2160
         TabIndex        =   13
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "A Fecha:"
         Height          =   195
         Left            =   4680
         TabIndex        =   12
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Tasa:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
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
      ScaleWidth      =   10515
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   2340
      Width           =   10575
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   10665
      _ExtentX        =   18812
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F9 Salir        "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   3840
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
            Picture         =   "SisCasaEmpeño0208020306.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020306.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaTasaPreferencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaTasaPreferencial
'   ARCHIVO     : SisCasaEmpeño0208020306.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: TASA PREFERENCIAL
'   FECHA INICIO: 02-MAR-2011
'   FECHA U.MOD.: 31-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VDescripcion As String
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
    '----- Cargo Tipos de Sistema
    Tipo.AddItem "TRADICIONAL"
    Tipo.AddItem "PAGOS"
    Tipo.ListIndex = 0
    '----- Cargo Estatus Boletas
    CargoEstatusBoletas
    '----- Cargo Categorias
    CargaCategorias
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe de la Tasa
    If Val(Campo(0).Text) = 0 Then
       MensajeError "Importe de Tasa Preferencial Inválido"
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
    Tipo.Enabled = False
    Categoria.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    DoEvents
    Campo(0).BackColor = WHITE
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    '----- Inicializo Valores
    Sql1 = "": Sql2 = "": Sql3 = ""
    Screen.MousePointer = 11
    '----- Determino Filtros
    If Tipo.Text = "TRADICIONAL" Then
       '----- Tradicional
       If Boletas.Text = "VIGENTES" Then
          Sql1 = " AND Estatus = 'PE' "
       End If
       If Boletas.Text = "REFRENDADAS" Then
          Sql1 = " AND Estatus = 'LI' "
       End If
       If Boletas.Text = "LIQUIDADAS" Then
          Sql1 = " AND Estatus = 'EN' "
       End If
       If Boletas.Text = "ABONO A CAPITAL" Then
          Sql1 = " AND Estatus = 'AC' "
       End If
       If Boletas.Text = "CAMBIATE A PAGOS" Then
          Sql1 = " AND Estatus = 'CF' "
       End If
       If Boletas.Text = "ADJUDICADAS" Then
          Sql1 = " AND Estatus = 'RE' "
       End If
       If Boletas.Text = "CANCELADAS" Then
          Sql1 = " AND Estatus = 'CA' "
       End If
       If Boletas.Text = "TODAS" Then
          Sql1 = " AND Estatus IN ('EN','LI','PE','RE','AC','CF','CA') "
       End If
    Else
       '----- Pago Facil
       If Boletas.Text = "VIGENTES" Then
          Sql2 = " AND Estatus = 'PE' "
       End If
       If Boletas.Text = "LIQUIDADAS NORMALMENTE" Then
          Sql2 = " AND Estatus = 'FI' "
       End If
       If Boletas.Text = "LIQUIDADAS POR REESTRUCTURA DE PRESTAMO" Then
          Sql2 = " AND Estatus = 'FR' "
       End If
       If Boletas.Text = "LIQUIDADAS TOTALMENTE" Then
          Sql2 = " AND Estatus = 'FA' "
       End If
       If Boletas.Text = "LIQUIDADAS POR CAMBIO A TRADICIONAL" Then
          Sql2 = " AND Estatus = 'FC' "
       End If
       If Boletas.Text = "ADJUDICADAS" Then
          Sql2 = " AND Estatus = 'EN' "
       End If
       If Boletas.Text = "CANCELADAS" Then
          Sql2 = " AND Estatus = 'CA' "
       End If
       If Boletas.Text = "CANCELADAS POR ASIGNACION DE NUEVO FOLIO" Then
          Sql2 = " AND Estatus = 'CN' "
       End If
       If Boletas.Text = "CANCELADAS POR INCREMENTO DE FOLIO" Then
          Sql2 = " AND Estatus = 'CI' "
       End If
       If Boletas.Text = "CANCELADAS VIRTUALMENTE" Then
          Sql2 = " AND Estatus = 'CV' "
       End If
       If Boletas.Text = "TODAS" Then
          Sql2 = " AND Estatus IN ('PE','FI','FR','FA','FC','EN','CA','CN','CI','CV') "
       End If
    End If
    '----- Determino Categoría
    If Categoria.Text <> "TODAS LAS CATEGORIAS" Then
       Sql3 = " AND NoCategoria = " & Val(Left(Categoria.Text, 2)) & " "
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteTasaPreferencialBUFFER")
    '***************************************
    '*                                     *
    '*     Selecciono Datos de Boletas     *
    '*                                     *
    '***************************************
    Set D1 = New ADODB.Recordset
    If Tipo.Text = "TRADICIONAL" Then
       '----- Tradicional
       Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente " & _
             "FROM SICAEBoletas " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                   "SICAEBoletas.PInteres = " & Val(Campo(0).Text) & " AND " & _
                  "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql3
    Else
       '----- Pagos
       Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente " & _
             "FROM SICAEBoletas " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                   "SICAEBoletas.PInteres = " & Val(Campo(0).Text) & " AND " & _
                  "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2 & Sql3
    End If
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
           UpdateStatus NARANJA, "TASA PREFERENCIAL      " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Obtengo Valores
           VFecha = Format(Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"), ">")
           VDescripcion = Trim(DameDescripcionBoleta(D1!NoSucursal, D1!Folio))
           '----- Inserto Datos en Buffer de Impresión
           Sql = "INSERT INTO ReporteTasaPreferencialBUFFER(Folio, Cliente, Fecha, Descripcion, Categoria, Prestamo, Comision, Total, Tasa, Estatus, Periodo) " & _
                 "VALUES(" & D1!Folio & ", '" & D1!NombreCliente & "', '" & VFecha & "', '" & VDescripcion & "', '" & DameNombreCategoria(D1!NoCategoria) & "', " & D1!Prestamo & ", " & D1!Interes & ", " & D1!Prestamo + D1!Interes & ", " & D1!PInteres & ", '" & D1!Estatus & "', " & D1!Periodo & ")"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    Screen.MousePointer = 0
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteTasaPreferencialBUFFER"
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
       Tipo.Enabled = True
       Categoria.Enabled = True
       Campo(0).SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Reporte de Tasa Preferencial
    SCRParametro = "": SCROrden = 0
    VCRParametros = 13
    VCRReporte = "Sicae0208020306.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "TASA PREFERENCIAÑ"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaInicial": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "FechaFinal": CRParametros(9) = Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(10) = "Tasa": CRParametros(10) = Format(Campo(0).Text, "###,###,##0")
    TCRParametros(11) = "TipoReporte": CRParametros(11) = Tipo.Text
    TCRParametros(12) = "Categoria": CRParametros(12) = Categoria.Text
    TCRParametros(13) = "Boletas": CRParametros(13) = Boletas.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: TASA PREFERENCIAL"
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
    Tipo.Enabled = True
    Categoria.Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Tipo_Click()
    '----- Cargo Estatus Boletas
    CargoEstatusBoletas
    '----- Cargo Categorías
    CargaCategorias
End Sub
Private Sub Tipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Tipo_KeyPress(KeyAscii As Integer)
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
    If Tipo.Text = "TRADICIONAL" Then
       Boletas.Clear
       Boletas.AddItem "TODAS"
       Boletas.AddItem "VIGENTES"
       Boletas.AddItem "REFRENDADAS"
       Boletas.AddItem "LIQUIDADAS"
       Boletas.AddItem "ABONO A CAPITAL"
       Boletas.AddItem "CAMBIATE A PAGOS"
       Boletas.AddItem "ADJUDICADAS"
       Boletas.AddItem "CANCELADAS"
    Else
       Boletas.Clear
       Boletas.AddItem "TODAS"
       Boletas.AddItem "VIGENTES"
       Boletas.AddItem "LIQUIDADAS NORMALMENTE"
       Boletas.AddItem "LIQUIDADAS POR REESTRUCTURA DE PRESTAMO"
       Boletas.AddItem "LIQUIDADAS TOTALMENTE"
       Boletas.AddItem "LIQUIDADAS POR CAMBIO A TRADICIONAL"
       Boletas.AddItem "ADJUDICADAS"
       Boletas.AddItem "CANCELADAS"
       Boletas.AddItem "CANCELADAS POR ASIGNACION DE NUEVO FOLIO"
       Boletas.AddItem "CANCELADAS POR INCREMENTO DE FOLIO"
       Boletas.AddItem "CANCELADAS VIRTUALMENTE"
    End If
    Boletas.ListIndex = 0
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
             Categoria.AddItem Format(D0!NoCategoria, "00") + ": " + Trim(D0!NombreCategoria)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub

