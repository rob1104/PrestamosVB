VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesOperativosInventarioRealVSFisico 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Inventario Real .VS. Físico"
   ClientHeight    =   3180
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8430
   Icon            =   "SisCasaEmpeño0210060202.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3180
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1755
      Left            =   60
      TabIndex        =   8
      Top             =   900
      Width           =   8295
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   2760
         Picture         =   "SisCasaEmpeño0210060202.frx":030A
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
         TabIndex        =   5
         Top             =   1380
         Width           =   1635
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   2
         Top             =   600
         Width           =   6675
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   3
         Top             =   960
         Width           =   6675
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Código"
         Height          =   195
         Index           =   0
         Left            =   1500
         TabIndex        =   4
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
         Left            =   1500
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
         Caption         =   "Fecha Inventario:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Orden Reporte:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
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
      ScaleWidth      =   8235
      TabIndex        =   7
      Top             =   2760
      Width           =   8295
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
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
            Picture         =   "SisCasaEmpeño0210060202.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060202.frx":31D0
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
Attribute VB_Name = "MEReportesOperativosInventarioRealVSFisico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesOperativosRealVSFisico
'   ARCHIVO     : SisCasaEmpeño0210060202.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: INVENTARIO REAL .VS. FISICO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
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
    SBUFFER.Execute ("DELETE FROM InventarioRealVSFisicoBUFFER")
    Sql1 = "": Sql2 = ""
    '----- Checo Clasificaciones
    If Datos(0).Text <> "TODAS" Then
       Sql1 = " AND SICAEInventarioFisico.NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " "
    End If
    '----- Checo Sub Clasificaciones
    If Datos(1).Text <> "TODAS" Then
       Sql2 = " AND SICAEInventarioFisico.NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " "
    End If
    '----- Determino Filtros
    Sql3 = ""
    If Datos(0).Text <> "TODAS" Or Datos(1).Text <> "TODAS" Then
       If Datos(0).Text <> "TODAS" And Datos(1).Text = "TODAS" Then
          Sql3 = "HAVING SICAECatalogoProductos.NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " "
       Else
          Sql3 = "HAVING SICAECatalogoProductos.NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND SICAECatalogoProductos.NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " "
       End If
    End If
    '----- Selecciono Datos de Inventario FISICO
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEInventarioFisico.FechaInventario, SICAEInventarioFisico.NoClasificacion, SICAECatalogoClasificaciones.Descripcion AS NombreClasificacion, SICAEInventarioFisico.NoSubClasificacion, SICAECatalogoSubClasificaciones.Descripcion AS NombreSubClasificacion, SICAEInventario.NoCodigo, SICAECatalogoProductos.Descripcion, Sum(SICAEInventario.Cantidad) AS SReal, Sum(SICAEInventarioFisico.Cantidad) AS SFisico " & _
          "FROM (((SICAEInventario " & _
          "INNER JOIN SICAEInventarioFisico ON (SICAEInventario.NoSubClasificacion = SICAEInventarioFisico.NoSubClasificacion) AND " & _
                                              "(SICAEInventario.NoClasificacion = SICAEInventarioFisico.NoClasificacion) AND " & _
                                              "(SICAEInventario.NoCodigo = SICAEInventarioFisico.NoCodigo)) " & _
          "INNER JOIN SICAECatalogoClasificaciones ON SICAEInventarioFisico.NoClasificacion = SICAECatalogoClasificaciones.NoClasificacion) " & _
          "INNER JOIN SICAECatalogoSubClasificaciones ON (SICAEInventarioFisico.NoSubClasificacion = SICAECatalogoSubClasificaciones.NoSubClasificacion) AND " & _
                                                        "(SICAEInventarioFisico.NoClasificacion = SICAECatalogoSubClasificaciones.NoClasificacion)) " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEInventarioFisico.NoCodigo = SICAECatalogoProductos.NoCodigo) AND " & _
                                               "(SICAEInventarioFisico.NoClasificacion = SICAECatalogoProductos.NoClasificacion) AND " & _
                                               "(SICAEInventarioFisico.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) " & _
          "GROUP BY SICAEInventarioFisico.FechaInventario, SICAEInventarioFisico.NoClasificacion, SICAECatalogoClasificaciones.Descripcion, SICAEInventarioFisico.NoSubClasificacion, SICAECatalogoSubClasificaciones.Descripcion, SICAEInventario.NoCodigo, SICAECatalogoProductos.Descripcion " & _
          "HAVING SICAEInventarioFisico.FechaInventario = '" & Format(Fecha.Text, "yyyymmdd") & "' " & Sql1 & Sql2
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
           UpdateStatus NARANJA, "INVENTARIO REAL VS FISICO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO InventarioRealVSFisicoBUFFER(NoClasificacion, NombreClasificacion, NoSubClasificacion, NombreSubClasificacion, NoCodigo, Descripcion, CReal, CFisico) " & _
                 "VALUES(" & D1!NoClasificacion & ", '" & D1!NombreClasificacion & "', " & D1!NoSubClasificacion & ", '" & D1!NombreSubClasificacion & "', " & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!SReal & ", " & D1!SFisico & ")"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Selecciono Datos de Inventario REAL para agregar los que no se levantaron en el fisico
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEInventario.NoCodigo, SICAECatalogoProductos.Descripcion, SICAECatalogoProductos.NoClasificacion, SICAECatalogoClasificaciones.Descripcion AS NombreClasificacion, SICAECatalogoProductos.NoSubClasificacion, SICAECatalogoSubClasificaciones.Descripcion AS NombreSubClasificacion, Sum(SICAEInventario.Cantidad) AS SCantidad " & _
          "FROM ((SICAEInventario " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEInventario.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) AND " & _
                                               "(SICAEInventario.NoClasificacion = SICAECatalogoProductos.NoClasificacion) AND " & _
                                               "(SICAEInventario.NoCodigo = SICAECatalogoProductos.NoCodigo)) " & _
          "INNER JOIN SICAECatalogoClasificaciones ON SICAECatalogoProductos.NoClasificacion = SICAECatalogoClasificaciones.NoClasificacion) " & _
          "INNER JOIN SICAECatalogoSubClasificaciones ON (SICAECatalogoProductos.NoClasificacion = SICAECatalogoSubClasificaciones.NoClasificacion) AND " & _
                                                        "(SICAECatalogoProductos.NoSubClasificacion = SICAECatalogoSubClasificaciones.NoSubClasificacion) " & _
          "GROUP BY SICAEInventario.NoCodigo, SICAECatalogoProductos.Descripcion, SICAECatalogoProductos.NoClasificacion, SICAECatalogoClasificaciones.Descripcion, SICAECatalogoProductos.NoSubClasificacion, SICAECatalogoSubClasificaciones.Descripcion " & Sql3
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
           UpdateStatus NARANJA, "INVENTARIO REAL VS FISICO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Verifico si el Producto ya existe en el Buffer
           Set D2 = New ADODB.Recordset
           Sql = "SELECT * FROM InventarioRealVSFisicoBUFFER WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                                  "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                                  "NoCodigo = " & D1!NoCodigo
           D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
           If Datavacio(D2, "") = True Then
              '----- Inserto Datos en Buffer
              Sql = "INSERT INTO InventarioRealVSFisicoBUFFER(NoClasificacion, NombreClasificacion, NoSubClasificacion, NombreSubClasificacion, NoCodigo, Descripcion, CReal, CFisico) " & _
                    "VALUES(" & D1!NoClasificacion & ", '" & D1!NombreClasificacion & "', " & D1!NoSubClasificacion & ", '" & D1!NombreSubClasificacion & "', " & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!SCantidad & ", 0)"
              SBUFFER.Execute (Sql)
           End If
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM InventarioRealVSFisicoBUFFER"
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
    '----- Impresión del Inventario Real .vs. Físico
    SCROrden = 0
    If Orden(0).Value = True Then
       SCRParametro = "NoCodigo"
    Else
       SCRParametro = "Descripcion"
    End If
    VCRParametros = 8
    VCRReporte = "Sicae0210060202.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "INVENTARIO REAL .VS. FISICO"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaInventario": CRParametros(8) = Format(Format(Fecha.Text, "dd-mmm-yyyy"), ">")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: INVENTARIO REAL .VS. FISICO"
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

