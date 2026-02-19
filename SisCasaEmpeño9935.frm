VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEMuestraCatalogoProductos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Selección del Catálogo de Productos"
   ClientHeight    =   7560
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   10710
   Icon            =   "SisCasaEmpeño9935.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7560
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CatFechas 
      Height          =   315
      Index           =   0
      Left            =   2520
      Picture         =   "SisCasaEmpeño9935.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Muestra Calendario"
      Top             =   960
      Width           =   315
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   7620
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
            Picture         =   "SisCasaEmpeño9935.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":27BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":2AD8
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9935.frx":2F2A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1395
      Left            =   9120
      TabIndex        =   6
      Top             =   1380
      Width           =   1635
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Alfabético"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   780
         Width           =   1035
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Numérico"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   540
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   60
         TabIndex        =   7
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
      Left            =   1320
      Top             =   7860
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
      Bindings        =   "SisCasaEmpeño9935.frx":3244
      Height          =   6135
      Left            =   60
      TabIndex        =   2
      Top             =   1380
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   10821
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      ColumnHeaders   =   -1  'True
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
         DataField       =   "NoClasificacion"
         Caption         =   "Clas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NoSubClasificacion"
         Caption         =   "SClas"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "NoCodigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Descripcion"
         Caption         =   "Nombre del Producto"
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
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   599.811
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   629.858
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   1590.236
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   5520.189
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Confirmar Selección"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar Selección"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   " F8 Búsqueda "
            Object.ToolTipText     =   "Búsqueda"
            ImageIndex      =   7
         EndProperty
      EndProperty
      BorderStyle     =   1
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
      Top             =   960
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
      Caption         =   "Fecha de Alta:"
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   1020
      Width           =   1455
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Cancelar 
         Caption         =   "Cancelar"
         Shortcut        =   {F7}
      End
      Begin VB.Menu Mnu_Opciones_Buscar 
         Caption         =   "Búsqueda"
         Shortcut        =   {F8}
      End
   End
End
Attribute VB_Name = "MEMuestraCatalogoProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEMuestraCatalogoProductos
'   ARCHIVO     : SisCasaEmpeño9935.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: SELECCION DEL CATALOGO DE PRODUCTOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub CatFechas_Click(Index As Integer)
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha(Index).SetFocus
       Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Screen.MousePointer = 11
    '----- Se carga la Tabla de Productos
    SqlCargaNUME = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                              "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                              "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                              "ORDER BY NoCodigo"
    SqlCargaALFA = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                              "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                              "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                              "ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open SqlCargaNUME, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    DataGrid1.SetFocus
End Sub
Private Sub DataGrid1_DblClick()
    Mnu_Opciones_Confirmar_Click
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       Mnu_Opciones_Confirmar_Click
    End If
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       VarPaso11 = ""
       VarPaso12 = ""
       Unload Me
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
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
       Screen.MousePointer = 11
       '----- Se carga la Tabla de Productos
       SqlCargaNUME = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                                 "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                                 "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                                 "ORDER BY NoCodigo"
       SqlCargaALFA = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                                 "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                                 "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                                 "ORDER BY Descripcion"
       Set D1 = New ADODB.Recordset
       D1.Open SqlCargaNUME, SCONEXION, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       Screen.MousePointer = 0
       DataGrid1.SetFocus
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
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Se carga la Tabla de Productos
    If SqlCargaNUME = "" Then SqlCargaNUME = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                                                        "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                                                        "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                                                        "ORDER BY NoCodigo"
    If SqlCargaNUME = "" Then SqlCargaALFA = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                                                        "NoSubClasificacion = " & NoSubClasificacionPASO & " AND " & _
                                                                                        "FechaAlta = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                                                                        "ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open SqlCargaNUME, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Buscar_Click()
    '------ Buscar Datos
    If Datavacio(Data1.Recordset, "") = False Then
       PalabraBuscar = ""
       MEBusqueda.Show 1
       If Vacio(PalabraBuscar) = "S" Then
          DataGrid1.SetFocus
          Exit Sub
       End If
       '----- Búsqueda de Palabra en Grid
       Data1.Recordset.MoveFirst
       If ONumerico.Value = True Then
          '----- Búsqueda Numérica o Clave
          Data1.Recordset.Find "NoCodigo = " & Val(PalabraBuscar)
       Else
          '----- Búsqueda Alfabética
          Data1.Recordset.Find "Descripcion Like '" & PalabraBuscar & CaracterBUSQUEDA & "'"
       End If
       If Data1.Recordset.EOF = True Then
          Data1.Recordset.MoveFirst
          DoEvents
          Mensaje "Dato NO Encontrado en el Catálogo"
          DataGrid1.BackColor = YELLOW
       End If
       DataGrid1.SetFocus
    End If
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Selección
    VarPaso11 = ""
    VarPaso12 = ""
    Unload Me
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Confirmar Selección
    If Datavacio(Data1.Recordset, "") = False Then
       VarPaso11 = Data1.Recordset!NoCodigo
       VarPaso12 = Data1.Recordset!Descripcion
    Else
       VarPaso11 = ""
       VarPaso12 = ""
    End If
    Unload Me
End Sub
Private Sub OAlfabetico_Click()
    '----- Orden del Catálogo Alfabético
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlCargaALFA, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    DataGrid1.SetFocus
End Sub
Private Sub OAlfabetico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    OAlfabetico_Click
End Sub
Private Sub ONumerico_Click()
    '----- Orden del Catálogo Numérico o Clave
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlCargaNUME, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    DataGrid1.SetFocus
End Sub
Private Sub ONumerico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ONumerico_Click
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2  '----- Canclear
                Mnu_Opciones_Cancelar_Click
           Case Is = 3  '----- Búsqueda de Datos
                Mnu_Opciones_Buscar_Click
    End Select
End Sub
