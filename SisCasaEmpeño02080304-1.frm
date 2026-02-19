VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCatalogosCapitalTrabajo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Capital de Trabajo"
   ClientHeight    =   7875
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9330
   Icon            =   "SisCasaEmpeño02080304-1.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7875
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Imprimir 
      Caption         =   "&Imprimir Relación"
      Height          =   855
      Left            =   7740
      Picture         =   "SisCasaEmpeño02080304-1.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2700
      Width           =   1515
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   2
      Left            =   3720
      TabIndex        =   7
      Top             =   7380
      Width           =   2235
   End
   Begin VB.ComboBox TipoMovimiento 
      Height          =   315
      Left            =   3720
      TabIndex        =   6
      Top             =   7020
      Width           =   2235
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   780
      TabIndex        =   0
      Top             =   960
      Width           =   8475
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1380
      TabIndex        =   4
      Top             =   6660
      Width           =   555
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   3720
      TabIndex        =   5
      Top             =   6660
      Width           =   5535
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1215
      Left            =   7740
      TabIndex        =   10
      Top             =   1380
      Width           =   1635
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Alfabético"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   780
         Width           =   1215
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Numérico"
         Height          =   195
         Left            =   180
         TabIndex        =   2
         Top             =   540
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   60
         TabIndex        =   14
         Top             =   120
         Width           =   1395
      End
      Begin VB.Line Line1 
         X1              =   -60
         X2              =   1500
         Y1              =   420
         Y2              =   420
      End
      Begin VB.Shape Shape1 
         Height          =   1155
         Left            =   0
         Top             =   0
         Width           =   1515
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   720
      Top             =   8040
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
      Bindings        =   "SisCasaEmpeño02080304-1.frx":0614
      Height          =   5175
      Left            =   60
      TabIndex        =   1
      Top             =   1380
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   9128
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "NoMovimiento"
         Caption         =   "No."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Concepto"
         Caption         =   "Concepto"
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
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   854.929
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   6134.74
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   9330
      _ExtentX        =   16457
      _ExtentY        =   1588
      ButtonWidth     =   2593
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F1 Alta"
            Object.ToolTipText     =   "Alta"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F2 Baja"
            Object.ToolTipText     =   "Baja"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F3 Cambio"
            Object.ToolTipText     =   "Cambio"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   7980
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":0628
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":0F02
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":121C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":1536
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":1850
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":1B6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":1E84
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":219E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":24B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":2D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":30AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304-1.frx":34FE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label LCapitalTrabajo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   6120
      TabIndex        =   18
      Top             =   7080
      Width           =   3135
   End
   Begin VB.Label Label6 
      Caption         =   "Importe:"
      Height          =   195
      Left            =   2160
      TabIndex        =   17
      Top             =   7440
      Width           =   2115
   End
   Begin VB.Label Label3 
      Caption         =   "Tipo de Movimiento:"
      Height          =   255
      Left            =   2160
      TabIndex        =   16
      Top             =   7080
      Width           =   2235
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   15
      Top             =   1020
      Width           =   2115
   End
   Begin VB.Label Label4 
      Caption         =   "No. Movimiento:"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Concepto:"
      Height          =   195
      Left            =   2160
      TabIndex        =   12
      Top             =   6720
      Width           =   2115
   End
   Begin VB.Label Estatus 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7740
      TabIndex        =   11
      Top             =   6240
      Width           =   1515
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Alta 
         Caption         =   "Alta"
         Shortcut        =   {F1}
      End
      Begin VB.Menu Mnu_Opciones_Baja 
         Caption         =   "Baja"
         Shortcut        =   {F2}
      End
      Begin VB.Menu Mnu_Opciones_Cambio 
         Caption         =   "Cambio"
         Shortcut        =   {F3}
      End
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Cancelar 
         Caption         =   "Cancelar"
         Shortcut        =   {F7}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCatalogosCapitalTrabajo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosCapitalTrabajo
'   ARCHIVO     : SisCasaEmpeño02080304-1.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: CAPITAL DE TRABAJO
'   FECHA INICIO: 19-AGO-2011
'   FECHA U.MOD.: 19-AGO-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim Sugerido As Double
Dim SwGraba As Integer
Dim KeyFind As Integer
Dim SwBuscar As Integer
Dim VCapitalTrabajo As Double
Dim VFecha As String
Dim VEntrada As Double
Dim VSalida As Double
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoMovimiento), 0, Data1.Recordset!NoMovimiento)
       Campo(1).Text = IIf(IsNull(Data1.Recordset!Concepto), "", Trim(Data1.Recordset!Concepto))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!ImporteMovimiento), "$0.00", Format(Data1.Recordset!ImporteMovimiento, "$###,###,##0.00"))
       TipoMovimiento.ListIndex = IIf(IsNull(Data1.Recordset!TipoMovimiento), 0, IIf(Data1.Recordset!TipoMovimiento = "E", 0, 1))
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Orden.Enabled = True
    Buscar.Enabled = True
    For I = 0 To 2
        Campo(I).Enabled = False
    Next I
    TipoMovimiento.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 2
        Campo(I).Enabled = True
    Next I
    TipoMovimiento.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 2
        Campo(I).Text = ""
    Next I
    TipoMovimiento.ListIndex = 0
End Sub
Private Sub Inicio()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = True
    Toolbar1.Buttons(2).Visible = True
    Toolbar1.Buttons(3).Visible = True
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = True
    Mnu_Opciones_Baja.Visible = True
    Mnu_Opciones_Cambio.Visible = True
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
    Imprimir.Enabled = True
End Sub
Private Sub CambiaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = True
    Toolbar1.Buttons(5).Visible = True
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Baja.Visible = False
    Mnu_Opciones_Cambio.Visible = False
    Mnu_Opciones_Confirmar.Visible = True
    Mnu_Opciones_Cancelar.Visible = True
    Mnu_Opciones_Salir.Visible = True
    Imprimir.Enabled = False
End Sub
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data1.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data1.Recordset.MoveFirst
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       Data1.Recordset.Find "Concepto Like '" & Buscar.Text & CaracterBUSQUEDA & "'"
    Else
       '----- Búsqueda Numérica
       Data1.Recordset.Find "NoMovimiento = " & Val(Buscar.Text)
    End If
    SwBuscar = 0
    If Data1.Recordset.EOF = True Then
       Mensaje "Dato NO Encontrado en el Catálogo"
       Data1.Recordset.MoveFirst
       Buscar.BackColor = YELLOW
       Buscar.SelStart = 0
       Buscar.SelLength = Len(Buscar.Text)
       ValorFirst = Buscar.Text
    End If
    LlenaCampos
End Sub
Private Sub Buscar_GotFocus()
    Buscar.BackColor = YELLOW
    Buscar.SelStart = 0
    Buscar.SelLength = Len(Buscar.Text)
    ValorFirst = Buscar.Text
End Sub
Private Sub Buscar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Buscar.Text = ValorFirst
    End If
End Sub
Private Sub Buscar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Vacio(Buscar.Text) = "S" Then
          Refresca
       End If
       LlenaCampos
       DataGrid1.SetFocus
    End If
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       KeyAscii = SetKey(KeyAscii, "1")
    Else
       '----- Búsqueda Numérica
       KeyAscii = SetKey(KeyAscii, "6")
    End If
End Sub
Private Sub Buscar_LostFocus()
    Buscar.BackColor = WHITE
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 2 Then Campo(2).Text = Format(Campo(2).Text, "############0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido Campo NO vacio
          If Vacio(Campo(0).Text) = "S" Then Exit Sub
          '----- Valido que no exista el Número de Movimiento
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "NoMovimiento = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "El Número de Movimiento YA Existe"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 2 Then Campo(2).Text = Format(Campo(2).Text, "$###,###,##0.00")
    Campo(Index).BackColor = WHITE
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Buscar.SetFocus
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If SwBuscar = 0 Then
       LlenaCampos
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    SwGraba = 0
    SwBuscar = 0
    Estatus.Caption = ""
    '----- Cargo Tipos de Movimientos
    TipoMovimiento.AddItem "ENTRADA"
    TipoMovimiento.AddItem "SALIDA"
    TipoMovimiento.ListIndex = 0
    '----- Inicializo Valores
    Inicializa
    '----- Lleno Tabla de Capital de Trabajo
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " ORDER BY NoMovimiento"
    SqlALF = "SELECT * FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " ORDER BY Concepto"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 60
    Campo(0).MaxLength = 4
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 15
    '----- Despliego Capital de Trabajo
    DespliegoCapitalTrabajo
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '----- Valido si hay Movimientos pendientes antes de salir
    If SwGraba <> 0 Then
       If Siono("Existe un Movimiento Pendiente" & Salto & "Desea Cancelarlo ? ") = False Then
          Cancel = True
       End If
    End If
End Sub
Private Sub Imprimir_Click()
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteCapitalTrabajoBUFFER")
    '----- Imprimir Relación de Movimientos de Capital de Trabajo
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " " & _
                                            "ORDER BY NoMovimiento"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Convierto Fecha
             VFecha = Format(Mid(D0!Fecha, 7, 2) + "/" + Mid(D0!Fecha, 5, 2) + "/" + Mid(D0!Fecha, 1, 4), "dd-mmm-yyyy")
             '----- Determino Importe
             If D0!TipoMovimiento = "E" Then
                VEntrada = D0!ImporteMovimiento
                VSalida = 0
             Else
                VSalida = D0!ImporteMovimiento
                VEntrada = 0
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteCapitalTrabajoBUFFER(NoMovimiento, Fecha, Hora, Concepto, Entrada, Salida, Usuario) " & _
                   "VALUES(" & D0!NoMovimiento & ", '" & VFecha & "', '" & D0!Hora & "', '" & D0!Concepto & "', " & VEntrada & ", " & _
                   VSalida & ", '" & DameUsuario(D0!NoUsuario) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCapitalTrabajoBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Relación de Movimientos de Capital de Trabajo
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 7
       VCRReporte = "Sicae02080304-1.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "RELACION DE MOVIMIENTOS DE CAPITAL DE TRABAJO"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: RELACION DE MOVIMIENTOS DE CAPITAL DE TRABAJO"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
End Sub
Private Sub Mnu_Opciones_Alta_Click()
    '----- Sugiero Número Siguientre
    Sugerido = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Max(NoMovimiento) AS Ultimo FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sugerido = IIf(IsNull(D1!Ultimo), 0, D1!Ultimo) + 1
    Else
       Sugerido = 1
    End If
    D1.Close
    '----- Alta de Capital de Trabajo
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    Campo(0).Text = Sugerido
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Capital de Trabajo
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CAPITAL DE TRABAJO dado de Alta"
       Exit Sub
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    Orden.Enabled = False
    KeyFind = Val(Campo(0).Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = NARANJA
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    If Siono("Desea Continuar con la BAJA ? ") = True Then
       '----- Se realiza Baja Física
       Sql = "DELETE FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "NoMovimiento = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
       SwGraba = 0
       '----- Despliego y Actualizo Capital de Trabajo en Parámetros del Sistema
       DespliegoCapitalTrabajo
       ActualizaCapitalTrabajo
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoMovimiento = " & KeyFind
    End If
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Capital de Trabajo
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CAPITAL DE TRABAJO dado de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLACK
    Campo(0).Enabled = False
    Campo(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoMovimiento = " & KeyFind
    End If
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Validaciones para altas y cambios
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Valido Concepto de Capital de Trabajo
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir el Concepto del Movimiento del Capital de Trabajo"
          Campo(1).SetFocus
          Exit Sub
       End If
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido el Número de Movimiento
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de existir el Número de Movimiento"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no exista el Número de Movimiento
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECapitalTrabajo WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "NoMovimiento = " & Val(Campo(0).Text)
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "El Número de Movimiento YA Existe"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   KeyFind = Val(Campo(0).Text)
                   Sql = "INSERT INTO SICAECapitalTrabajo(NoSucursal, NoMovimiento, Fecha, Hora, Concepto, TipoMovimiento, ImporteMovimiento, NoUsuario)" & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & Val(Campo(0).Text) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & _
                         Campo(1).Text & "', '" & Left(TipoMovimiento.Text, 1) & "', " & Val(Format(Campo(2).Text, "000000000000000.00")) & ", " & NoUsuarioGLOBAL & ")"
                   SCONEXION.Execute (Sql)
                   '----- Despliego y Actualizo Capital de Trabajo en Parámetros del Sistema
                   DespliegoCapitalTrabajo
                   ActualizaCapitalTrabajo
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAECapitalTrabajo SET Concepto = '" & Campo(1).Text & "', " & _
                                                        "TipoMovimiento = '" & Left(TipoMovimiento.Text, 1) & "', " & _
                                                        "ImporteMovimiento = " & Val(Format(Campo(2).Text, "00000000000000.00")) & " " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "NoMovimiento = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Despliego y Actualizo Capital de Trabajo en Parámetros del Sistema
                   DespliegoCapitalTrabajo
                   ActualizaCapitalTrabajo
                Else
                   Campo(1).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoMovimiento = " & KeyFind
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub OAlfabetico_Click()
    '----- Orden del Catálogo Alfabético
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub OAlfabetico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    OAlfabetico_Click
End Sub
Private Sub ONumerico_Click()
    '----- Orden del Catálogo Numérico o Clave
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub ONumerico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ONumerico_Click
End Sub
Private Sub TipoMovimiento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoMovimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Alta
                Mnu_Opciones_Alta_Click
           Case Is = 2  '----- Baja
                Mnu_Opciones_Baja_Click
           Case Is = 3  '----- Cambio
                Mnu_Opciones_Cambio_Click
           Case Is = 4  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 5  '----- Cancelar
                Mnu_Opciones_Cancelar_Click
           Case Is = 6 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Refresca()
    '----- Refresca el Data Recordset del Catálogo
    Set D1 = New ADODB.Recordset
    If ONumerico.Value = True Then
       D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Else
       D1.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    End If
    Set Data1.Recordset = D1
End Sub
Private Sub DespliegoCapitalTrabajo()
    '----- Despliego Capital Trabajo
    VCapitalTrabajo = DameCapitalTrabajoREAL(NoSucursalGLOBAL)
    LCapitalTrabajo.Caption = "Capital de Trabajo" + Salto + _
                              Format(VCapitalTrabajo, "$###,###,##0.00")
    LCapitalTrabajo.Refresh
End Sub
Private Sub ActualizaCapitalTrabajo()
    '----- Despliego Capital Trabajo
    VCapitalTrabajo = DameCapitalTrabajoREAL(NoSucursalGLOBAL)
    '----- Actualizo Parámetros del Sistema
    Sql = "UPDATE SICAECatalogoSucursales SET CapitalTrabajo = " & Val(Format(VCapitalTrabajo, "00000000000000.00")) & " " & _
                                             "WHERE SysKey = 1"
    SCONEXION.Execute (Sql)
End Sub


