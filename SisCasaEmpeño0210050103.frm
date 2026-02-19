VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MEUtileriasInventarioCambioCodigosProductos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Inventario: Cambio de Códigos de Productos"
   ClientHeight    =   9135
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12375
   Icon            =   "SisCasaEmpeño0210050103.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9135
   ScaleWidth      =   12375
   StartUpPosition =   1  'CenterOwner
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
      Left            =   3000
      ScaleHeight     =   255
      ScaleWidth      =   9255
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   8700
      Width           =   9315
   End
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   12255
      Begin VB.CommandButton Ver 
         Caption         =   "&Ver"
         Height          =   795
         Left            =   10620
         Picture         =   "SisCasaEmpeño0210050103.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Ver Productos"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton Otro 
         Caption         =   "&Cambiar"
         Height          =   795
         Left            =   11400
         Picture         =   "SisCasaEmpeño0210050103.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Cambiar de Clasificación y Sub Clasificación"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   2
         Left            =   1500
         TabIndex        =   1
         Top             =   600
         Width           =   9015
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   0
         Top             =   240
         Width           =   9015
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   1755
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   300
         Width           =   1635
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   9600
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "SisCasaEmpeño0210050103.frx":091E
      Height          =   6435
      Left            =   60
      TabIndex        =   4
      Top             =   2160
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   11351
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "NoCodigo"
         Caption         =   "Codigo Actual"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "00000000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "DClasificacion"
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Fotografia"
         Caption         =   "Código Nuevo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Descripcion"
         Caption         =   "Descripción"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         ScrollBars      =   2
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   390.047
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   1409.953
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   8414.93
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   12375
      _ExtentX        =   21828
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
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F9 Salir       "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   9420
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
            Picture         =   "SisCasaEmpeño0210050103.frx":0932
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":120C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":1526
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":1840
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":1B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":1E74
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":218E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":24A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":27C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":309C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050103.frx":34EE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label LEstatus 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2100
      TabIndex        =   9
      Top             =   8700
      Width           =   795
   End
   Begin VB.Label Label1 
      Caption         =   "Códigos Cambiados:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   8760
      Width           =   2595
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MEUtileriasInventarioCambioCodigosProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'************************************************************************************************
'
'   FORMA       : MEUtileriasInventarioCambioCodigosProductos
'   ARCHIVO     : SisCasaEmpeño0210050103.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: INVENTARIO: CAMBIO DE CODIGOS DE PRODUCTOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'************************************************************************************************
Option Explicit
Dim SwGraba As Integer
Private Sub DataGrid1_DblClick()
    If SwGraba <> 0 Then
       HazCambioCantidad
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       If SwGraba <> 0 Then
          HazCambioCantidad
       End If
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub Datos_Click(Index As Integer)
    If Index = 1 Then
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
    If KeyAscii = 13 And (Index = 0 Or Index = 1) Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
       Ver.SetFocus
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    '----- Inicializo Valores
    SwGraba = 0
    Avance.Cls
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    SqlNUL = "SELECT * FROM MovimientosBUFFER WHERE NoCodigo = 0 ORDER BY NoCodigo"
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '----- Valido si hay Movimientos pendientes antes de salir
    CalculaTotales
    If LEstatus.Caption <> "0" Then
       If Siono("Existen Cambios Pendientes" & Salto & "Desea Cancelarlos ? ") = False Then
          Cancel = True
       End If
    End If
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    CalculaTotales
    If LEstatus.Caption <> "0" Then
       '----- Se pasan Cambios de Productos
       If Siono("Desea Guardar los Cambios de Códigos de Productos ? ") = True Then
          '----- Actualizo Precios
          Screen.MousePointer = 11
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM MovimientosBUFFER WHERE NoCodigo <> Fotografia ORDER BY NoCodigo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             D1.MoveLast
             Registros = D1.RecordCount
             D1.MoveFirst
             Avance.Cls
             Contador = 0
             For I = 1 To Registros
                 '----- Despliego Línea de Avance
                 Contador = Contador + 1
                 UpdateStatus NARANJA, "CAMBIANDO CODIGOS DE PRODUCTOS   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
                 '****************************************************
                 '*                                                  *
                 '*     CAMBIO CODIGOS DEL CATALOGO DE PRODUCTOS     *
                 '*                                                  *
                 '****************************************************
                 '----- Actualizo Código de Producto en CATALOGO
                 Sql = "UPDATE SICAECatalogoProductos SET NoCodigo = " & D1!Fotografia & ", " & _
                                                         "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                         "WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                               "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                               "NoCodigo = " & D1!NoCodigo
                 SCONEXION.Execute (Sql)
                 '*****************************************************
                 '*                                                   *
                 '*     CAMBIO CODIGOS DE PRODUCTOS EN INVENTARIO     *
                 '*                                                   *
                 '*****************************************************
                 '----- Actualizo Código de Producto en INVENTARIO
                 Sql = "UPDATE SICAEInventario SET NoCodigo = " & D1!Fotografia & " " & _
                                                  "WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                        "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                        "NoCodigo = " & D1!NoCodigo
                 SCONEXION.Execute (Sql)
                 '************************************************************
                 '*                                                          *
                 '*     CAMBIO CODIGOS DE PRODUCTOS EN INVENTARIO FISICO     *
                 '*                                                          *
                 '************************************************************
                 '----- Actualizo Código de Producto en INVENTARIO FISICO
                 Sql = "UPDATE SICAEInventarioFisico SET NoCodigo = " & D1!Fotografia & " " & _
                                                        "WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                              "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                              "NoCodigo = " & D1!NoCodigo
                 SCONEXION.Execute (Sql)
                 '********************************************************************
                 '*                                                                  *
                 '*     CAMBIO CODIGOS DE PRODUCTOS EN MOVIMIENTOS DE INVENTARIO     *
                 '*                                                                  *
                 '********************************************************************
                 '----- Actualizo Código de Producto en MOVIMIENTOS DE INVENTARIO
                 Sql = "UPDATE SICAEMovimientosInventarioDetalle SET NoCodigo = " & D1!Fotografia & " " & _
                                                                "WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                                      "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                                      "NoCodigo = " & D1!NoCodigo
                 SCONEXION.Execute (Sql)
                 '*****************************************************************
                 '*                                                               *
                 '*     CAMBIO CODIGOS DE PRODUCTOS EN REVALUACION DE PRECIOS     *
                 '*                                                               *
                 '*****************************************************************
                 '----- Actualizo Código de Producto en REVALUACION DE PRECIOS
                 Sql = "UPDATE SICAERevaluacionPrecios SET NoCodigo = " & D1!Fotografia & " " & _
                                                          "WHERE NoClasificacion = " & D1!NoClasificacion & " AND " & _
                                                                "NoSubClasificacion = " & D1!NoSubClasificacion & " AND " & _
                                                                "NoCodigo = " & D1!NoCodigo
                 SCONEXION.Execute (Sql)
                 '----- Siguiente Registro
                 D1.MoveNext
             Next I
             Avance.Cls
          End If
          Screen.MousePointer = 0
       Else
          DataGrid1.SetFocus
          Exit Sub
       End If
    End If
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
    '----- Establezco Controles
    Datos(1).Enabled = True
    Datos(2).Enabled = True
    Ver.Enabled = True
    SwGraba = 0
    Screen.MousePointer = 0
    Datos(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Otro_Click()
    CalculaTotales
    If LEstatus.Caption <> "0" Then
       If Siono("Existen Cambios Pendientes" & Salto & "Desea Cancelarlos ? ") = False Then
          Exit Sub
       End If
    End If
    '----- Otra Clasificación y SubClasificación
    Screen.MousePointer = 11
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
    '----- Establezco Controles
    Datos(1).Enabled = True
    Datos(2).Enabled = True
    Ver.Enabled = True
    SwGraba = 0
    Screen.MousePointer = 0
    Datos(1).SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Ver_Click()
    '----- Cargo Productos Seleccionados
    Screen.MousePointer = 11
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(1).Text) & " AND " & _
                                                      "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(1).Text), Datos(2).Text) & " " & _
                                                "ORDER BY NoCodigo"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Inserto Código de Producto de Catálogo
             Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, NoClasificacion, NoSubClasificacion, Fotografia, DClasificacion) " & _
                   "VALUES(" & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!NoClasificacion & ", " & D1!NoSubClasificacion & ", " & D1!NoCodigo & ", ' ')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Refresco Datos del Grid
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoCodigo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D2
    '----- Verifico si hay datos
    If Datavacio(Data1.Recordset, "") = True Then
       Screen.MousePointer = 0
       Mensaje "NO Hay Productos con la Clasificación y Sub Clasificación Seleccionadas"
       Datos(1).SetFocus
       Exit Sub
    End If
    '----- Calculo Totales
    CalculaTotales
    Screen.MousePointer = 0
    '----- Establezco Controles
    Datos(1).Enabled = False
    Datos(2).Enabled = False
    Ver.Enabled = False
    Otro.Enabled = True
    SwGraba = 1
    Screen.MousePointer = 0
    DataGrid1.SetFocus
End Sub
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(1).Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(1).AddItem Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(1).ListIndex = 0
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(1).Text) & " " & _
                                                        "ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(2).Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(2).AddItem Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(2).ListIndex = 0
    End If
End Sub
Private Sub HazCambioCantidad()
    '----- Proceso para Capturar el nuevo código de producto
    If SwGraba <> 0 Then
       CodigoPASO = Data1.Recordset!NoCodigo
       CodigoNuevoPASO = Data1.Recordset!Fotografia
       NoClasificacionPASO = Data1.Recordset!NoClasificacion
       NoSubClasificacionPASO = Data1.Recordset!NoSubClasificacion
       MECapturaNuevoCodigo.Titulo.Caption = Trim(Data1.Recordset!Descripcion)
       MECapturaNuevoCodigo.Show 1
       If CodigoNuevoPASO <> 0 Then
          Screen.MousePointer = 11
          '----- Actualizo Código de Producto
          Sql = "UPDATE MovimientosBUFFER SET Fotografia = " & CodigoNuevoPASO & ", " & _
                                             "DClasificacion = 'X' " & _
                                       "WHERE NoCodigo = " & CodigoPASO
          SBUFFER.Execute (Sql)
          '----- Refresco Grid
          Set D2 = New ADODB.Recordset
          Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoCodigo"
          D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D2
          '----- Posiciono último registro cambiado
          Data1.Recordset.MoveFirst
          Data1.Recordset.Find "NoCodigo = " & CodigoPASO
          CalculaTotales
          DataGrid1.SetFocus
          Sendkeys "{Down}"
          Screen.MousePointer = 0
       End If
    End If
End Sub
Private Sub CalculaTotales()
    '----- Calculo cuantos cambios de Código hubo
    Set D3 = New ADODB.Recordset
    Sql = "SELECT Count(DClasificacion) AS Marca FROM MovimientosBUFFER WHERE DClasificacion = 'X'"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       LEstatus.Caption = IIf(IsNull(D3!Marca), "0", Format(D3!Marca, "##0"))
       LEstatus.ForeColor = NARANJA
       LEstatus.Refresh
    Else
       LEstatus.Caption = "0"
       LEstatus.ForeColor = BLACK
       LEstatus.Refresh
    End If
End Sub

