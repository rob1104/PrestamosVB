VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesOperativosRevaluacionPrecios 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Revaluación de Precios"
   ClientHeight    =   3150
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9315
   Icon            =   "SisCasaEmpeño0210060210.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3150
   ScaleWidth      =   9315
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1755
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   9195
      Begin VB.CommandButton FechasRevaluacion 
         Height          =   315
         Left            =   3360
         Picture         =   "SisCasaEmpeño0210060210.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Lista de Fechas de Revaluación de Precios"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   3000
         Picture         =   "SisCasaEmpeño0210060210.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Descripción"
         Height          =   195
         Index           =   1
         Left            =   2760
         TabIndex        =   6
         Top             =   1380
         Width           =   1635
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1740
         TabIndex        =   3
         Top             =   600
         Width           =   7335
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1740
         TabIndex        =   4
         Top             =   960
         Width           =   7335
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Código"
         Height          =   195
         Index           =   0
         Left            =   1500
         TabIndex        =   5
         Top             =   1380
         Value           =   -1  'True
         Width           =   1335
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
         Left            =   1740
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
      Begin VB.Label Label5 
         Caption         =   "Fecha Revaluación:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Orden Reporte:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1020
         Width           =   1755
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
      ScaleWidth      =   9135
      TabIndex        =   8
      Top             =   2760
      Width           =   9195
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9315
      _ExtentX        =   16431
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
      Top             =   3300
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
            Picture         =   "SisCasaEmpeño0210060210.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060210.frx":34DA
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
Attribute VB_Name = "MEReportesOperativosRevaluacionPrecios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesOperativosRevaluacionPrecios
'   ARCHIVO     : SisCasaEmpeño0210060210.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: REVALUACION DE PRECIOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VRevPesos As Double
Dim DRevPorcentaje As Double
Dim VUtilidad As Double
Dim VFechaRevaluacion As String
Private Sub CatFechas_Click()
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha.Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha.SetFocus
       Exit Sub
    End If
    Fecha.Text = FechaPASO
    Fecha.SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Datos_Click(Index As Integer)
    If Index = 0 Then
       CargoSubClasificaciones
    End If
End Sub
Private Sub Datos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Datos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Fecha_GotFocus()
    Fecha.BackColor = YELLOW
    Fecha.SelStart = 0
    Fecha.SelLength = Len(Fecha.Text)
    ValorFirst = Fecha.Text
End Sub
Private Sub Fecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha.Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click
    End If
End Sub
Private Sub Fecha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha.Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha.Text = ValorFirst
          Fecha.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus()
    If ValidaFecha(Fecha.Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha.SetFocus
       Fecha.Text = ValorFirst
       Exit Sub
    End If
    Fecha.BackColor = WHITE
End Sub
Private Sub FechasRevaluacion_Click()
    '----- Lista de Fechas de Revaluación de Precios
    FechaPASO = ""
    MEDespliegaRevaluacionesPrecios.Show 1
    If Vacio(FechaPASO) = "N" Then
       Fecha.Text = FechaPASO
    End If
    Fecha.SetFocus
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 11
    '----- Doy valor a Fecha
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Frame1.Enabled = False
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM RevaluacionPreciosBUFFER")
    Sql1 = "": Sql2 = ""
    '----- Checo Clasificaciones
    If Datos(0).Text <> "TODAS" Then
       Sql1 = " AND SICAERevaluacionPrecios.NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " "
    End If
    '----- Checo Sub Clasificaciones
    If Datos(1).Text <> "TODAS" Then
       Sql2 = " AND SICAERevaluacionPrecios.NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " "
    End If
    '----- Selecciono Datos de Revaluación de Precios
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAERevaluacionPrecios.Anio, SICAERevaluacionPrecios.FechaRevaluacion, SICAERevaluacionPrecios.NoRevaluacion, SICAERevaluacionPrecios.NoUsuario, " & _
                 "SICAERevaluacionPrecios.Consecutivo, SICAERevaluacionPrecios.NoClasificacion, SICAECatalogoClasificaciones.Descripcion AS DescripcionClasificacion, SICAERevaluacionPrecios.NoSubClasificacion, " & _
                 "SICAECatalogoSubClasificaciones.Descripcion AS DescripcionSubClasificacion, SICAERevaluacionPrecios.NoCodigo, SICAECatalogoProductos.Descripcion AS DescripcionCodigo, SICAERevaluacionPrecios.PrecioAnterior, " & _
                 "SICAERevaluacionPrecios.PrecioRevaluado, SICAECatalogoProductos.Costo, SICAECatalogoProductos.Precio " & _
          "FROM ((SICAERevaluacionPrecios " & _
          "INNER JOIN SICAECatalogoClasificaciones ON SICAERevaluacionPrecios.NoClasificacion = SICAECatalogoClasificaciones.NoClasificacion) " & _
          "INNER JOIN SICAECatalogoSubClasificaciones ON SICAERevaluacionPrecios.NoClasificacion = SICAECatalogoSubClasificaciones.NoClasificacion AND " & _
                                                        "SICAERevaluacionPrecios.NoSubClasificacion = SICAECatalogoSubClasificaciones.NoSubClasificacion) " & _
          "INNER JOIN SICAECatalogoProductos ON SICAERevaluacionPrecios.NoClasificacion = SICAECatalogoProductos.NoClasificacion AND " & _
                                               "SICAERevaluacionPrecios.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion AND " & _
                                               "SICAERevaluacionPrecios.NoCodigo = SICAECatalogoProductos.NoCodigo " & _
          "WHERE SICAERevaluacionPrecios.FechaRevaluacion = '" & Format(Fecha.Text, "yyyymmdd") & "' " & Sql1 & Sql2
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
           UpdateStatus NARANJA, "REVALUACION DE INVENTARIO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Determino Fecha de Revaluación
           VFechaRevaluacion = Format(Mid(D1!FechaRevaluacion, 7, 2) + "/" + Mid(D1!FechaRevaluacion, 5, 2) + "/" + Mid(D1!FechaRevaluacion, 1, 4), "dd-mmm-yyyy")
           '----- Inicializo Valores
           VRevPesos = 0: DRevPorcentaje = 0: VUtilidad = 0
           '----- Calculo Revaluaciones y Utilidad
           VRevPesos = Abs(D1!Precio - D1!PrecioANTERIOR)
           If D1!Precio <> 0 Then
              DRevPorcentaje = Abs(100 - ((D1!PrecioANTERIOR / D1!Precio) * 100))
           End If
           VUtilidad = D1!Precio - D1!Costo
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO RevaluacionPreciosBUFFER(NoRevaluacion, NoClasificacion, DescripcionClasificacion, NoSubClasificacion, DescripcionSubClasificacion, NoCodigo, Descripcion, Costo, Precio, PrecioAnterior, RevaluacionPesos, RevaluacionPorcentaje, Utilidad, FechaRevaluacion, FechaDRevaluacion, Usuario) " & _
                 "VALUES(" & D1!NoRevaluacion & ", " & D1!NoClasificacion & ", '" & D1!DescripcionClasificacion & "', " & D1!NoSubClasificacion & ", '" & D1!DescripcionSubClasificacion & "', " & D1!NoCodigo & ", '" & D1!DescripcionCodigo & "', " & D1!Costo & ", " & D1!Precio & ",  " & D1!PrecioANTERIOR & ", " & VRevPesos & ", " & DRevPorcentaje & ", " & VUtilidad & ", '" & D1!FechaRevaluacion & "', '" & VFechaRevaluacion & "', '" & DameUsuario(D1!NoUsuario) & "')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM RevaluacionPreciosBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Frame1.Enabled = True
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Impresión de Revaluación de Precios
    SCROrden = 0
    If Orden(0).Value = True Then
       SCRParametro = "NoCodigo"
    Else
       SCRParametro = "Descripcion"
    End If
    VCRParametros = 8
    VCRReporte = "Sicae0210060210.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "REVALUACION DE PRECIOS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaRevaluacion": CRParametros(8) = Format(Format(Fecha.Text, "dd-mmm-yyyy"), ">")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: REVALUACION DE PRECIOS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
    Fecha.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Orden_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       Sendkeys "{Tab}"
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
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(0).Clear
       Datos(0).AddItem "TODAS"
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    If Datos(0).Text = "TODAS" Then
       Datos(1).Clear
       Datos(1).AddItem "TODAS"
       Datos(1).ListIndex = 0
    Else
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " " & _
                                                           "ORDER BY Descripcion"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          Datos(1).Clear
          Datos(1).AddItem "TODAS"
          While Not D0.EOF
                '----- Cargo la Descripción
                Datos(1).AddItem Format(D0!NoSubClasificacion, "000") + ": " + Trim(D0!Descripcion)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
          Datos(1).ListIndex = 0
       End If
    End If
End Sub

