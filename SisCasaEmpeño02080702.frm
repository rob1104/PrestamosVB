VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MECatalogosSubClasificaciones 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Opciones: Catálogos: Sub Clasificaciones"
   ClientHeight    =   5625
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9345
   Icon            =   "SisCasaEmpeño02080702.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   9345
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   1740
      TabIndex        =   9
      Top             =   5220
      Width           =   675
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   720
      Top             =   7620
      Width           =   1875
      _ExtentX        =   3307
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
      Caption         =   "Data 1"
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
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1275
      Left            =   7560
      TabIndex        =   10
      Top             =   2580
      Width           =   1875
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Alfabético"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   780
         Width           =   1335
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Sub Clasificación"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   540
         Value           =   -1  'True
         Width           =   1515
      End
      Begin VB.Shape Shape1 
         Height          =   1155
         Left            =   0
         Top             =   0
         Width           =   1695
      End
      Begin VB.Line Line1 
         X1              =   -60
         X2              =   1680
         Y1              =   420
         Y2              =   420
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   60
         TabIndex        =   13
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   3540
      TabIndex        =   8
      Top             =   4860
      Width           =   5715
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1740
      TabIndex        =   7
      Top             =   4860
      Width           =   675
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   780
      TabIndex        =   6
      Top             =   2160
      Width           =   8475
   End
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   9255
      Begin VB.CommandButton Otro 
         Caption         =   "&Cambiar"
         Height          =   795
         Left            =   8400
         Picture         =   "SisCasaEmpeño02080702.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Cambiar de Clasificación"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton Ver 
         Caption         =   "&Ver"
         Height          =   795
         Left            =   7620
         Picture         =   "SisCasaEmpeño02080702.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Ver Sub Clasificaciones"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox Clasificacion 
         Height          =   315
         Left            =   1200
         TabIndex        =   0
         Top             =   240
         Width           =   6315
      End
      Begin VB.Label Label13 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   300
         Width           =   1515
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9345
      _ExtentX        =   16484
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
            ImageIndex      =   10
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   12
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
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
            Picture         =   "SisCasaEmpeño02080702.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":34DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080702.frx":37F4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "SisCasaEmpeño02080702.frx":3B0E
      Height          =   2115
      Left            =   60
      TabIndex        =   14
      Top             =   2580
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   3731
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
         DataField       =   "NoSubClasificacion"
         Caption         =   "Sub Clasificación"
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
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   5534.929
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Caption         =   "Descripción CORTA:"
      Height          =   195
      Left            =   120
      TabIndex        =   19
      Top             =   5280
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
      Left            =   7680
      TabIndex        =   18
      Top             =   4440
      Width           =   1515
   End
   Begin VB.Label Label5 
      Caption         =   "Descripción:"
      Height          =   195
      Left            =   2580
      TabIndex        =   17
      Top             =   4920
      Width           =   2115
   End
   Begin VB.Label Label4 
      Caption         =   "Sub Clasificación:"
      Height          =   195
      Left            =   120
      TabIndex        =   16
      Top             =   4920
      Width           =   1635
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   15
      Top             =   2220
      Width           =   2115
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
Attribute VB_Name = "MECatalogosSubClasificaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECatalogosSubClasificaciones
'   ARCHIVO     : SisCasaEmpeño020801.frm
'   FUNCION     : CATALOGOS: SUBCLASIFICACIONES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 28-ENE-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind As Integer
Dim SwBuscar As Integer
Dim SwERROR As Integer
Dim SwInicio As Integer
Dim Sugerido As Integer
Dim CortaANTERIOR As String
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoSubClasificacion), 0, Data1.Recordset!NoSubClasificacion)
       Campo(1).Text = IIf(IsNull(Data1.Recordset!Descripcion), " ", Trim(Data1.Recordset!Descripcion))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!Corta), " ", Trim(Data1.Recordset!Corta))
       CortaANTERIOR = IIf(IsNull(Data1.Recordset!Corta), " ", Trim(Data1.Recordset!Corta))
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
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 2
        Campo(I).Enabled = True
    Next I
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 2
        Campo(I).Text = ""
    Next I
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
End Sub
Private Sub DesactivaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Baja.Visible = False
    Mnu_Opciones_Cambio.Visible = False
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
    Ver.Enabled = True
    Otro.Enabled = False
    Buscar.Enabled = False
    Orden.Enabled = False
    DataGrid1.Enabled = False
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    Campo(2).Enabled = False
End Sub
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data1.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data1.Recordset.MoveFirst
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       Data1.Recordset.Find "Descripcion Like '" & Buscar.Text & "*'"
    Else
       '----- Búsqueda Numérica
       Data1.Recordset.Find "NoSubClasificacion = " & Val(Buscar.Text)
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
          '----- Valido que no exista la Sub Clasificación
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                    "NoSubClasificacion = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "Sub Clasifiacación YA existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 2 And Campo(2).Text <> "**" Then
          If CortaANTERIOR <> Campo(2).Text Then
             '----- Valido que NO exista la Descripción CORTA de la Sub Clasificación
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                       "Corta = '" & Campo(2).Text & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                MensajeError "Descripción CORTA de la Sub Clasifiacación YA existente"
                Campo(2).Text = ""
                Campo(2).SetFocus
                Exit Sub
             End If
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Clasificacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Clasificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Ver.SetFocus
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If SwBuscar = 0 Then
       LlenaCampos
    End If
End Sub
Private Sub Form_Activate()
    If SwInicio = 1 Then
       SwERROR = 0
       '----- Cargo Clasificaciones
       CargoClasificaciones
       '----- Verifico si falta algun Catálogo
       Select Case SwERROR
              Case Is = 1
                   MensajeError "NO puede haber Captura de Sub Clasificaciones porque no hay Clasificaciones dadas de Alta"
                   Unload Me
       End Select
       '----- Inicializo Campos
       Inicializa
       SwInicio = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    DesactivaIconos
    SwGraba = 0
    SwBuscar = 0
    SwInicio = 1
    '----- Lleno Tabla de Sub Clasificaciones Vacia
    Set D1 = New ADODB.Recordset
    SqlNUL = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = 0 ORDER BY NoSubClasificacion"
    D1.Open SqlNUL, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 3
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 2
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
Private Sub Mnu_Opciones_Alta_Click()
    '----- Valido solo ADMINISTRADOR
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       '----- Obtengo Número de Autorización
       Actual = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
       Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Movimientos de Sub Clasificaciones al Departamento de Sistemas" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Movimientos a Sub Clasificaciones", "")
       '----- Comparo Autorización
       If Val(Actual) <> Val(Autorizacion) Then
          Mensaje "Usted NO está Autorizado para hacer movimientos" & Salto & _
                  "al Catálogo de Sub Clasificaciones"
          Exit Sub
       End If
    End If
    '----- Sugiero Número Siguientre
    Sugerido = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Max(NoSubClasificacion) AS Ultimo FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3))
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sugerido = IIf(IsNull(D1!Ultimo), 0, D1!Ultimo) + 1
    Else
       Sugerido = 1
    End If
    D1.Close
    '----- Alta de Sub Clasificaciones
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GREENAGUA
    DoEvents
    Campo(0).Text = Sugerido
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Sub Clasificaciones
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay SUB CLAISFICACIONES dadas de Alta"
       Exit Sub
    End If
    '----- Valido solo ADMINISTRADOR
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       '----- Obtengo Número de Autorización
       Actual = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
       Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Movimientos de Sub Clasificaciones al Departamento de Sistemas" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Movimientos a Sub Clasificaciones", "")
       '----- Comparo Autorización
       If Val(Actual) <> Val(Autorizacion) Then
          Mensaje "Usted NO está Autorizado para hacer movimientos" & Salto & _
                  "al Catálogo de Sub Clasificaciones"
          Exit Sub
       End If
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    KeyFind = Val(Campo(0).Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = RED
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    NBaja = DameCuantosRegistros("SUBPRO", Campo(0).Text)
    If NBaja <> 0 Then
       Mensaje "BAJA No procede debido a que hay " & NBaja & " Productos con esta Sub Clasificación, primero se debe de eliminar toda dependencia para continuar con la baja"
    Else
       If Siono("Desea Continuar con la BAJA ? ") = True Then
          '----- Se realiza Baja Física
          Data1.Recordset.Delete adAffectCurrent
          SwGraba = 0
       End If
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoSubClasificacion = " & KeyFind
    End If
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Sub Clasificaciones
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay SUB CLASIFICACIONES dadas de Alta"
       Exit Sub
    End If
    '----- Valido solo ADMINISTRADOR
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       '----- Obtengo Número de Autorización
       Actual = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
       Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Movimientos de Sub Clasificaciones al Departamento de Sistemas" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Movimientos a Sub Clasificaciones", "")
       '----- Comparo Autorización
       If Val(Actual) <> Val(Autorizacion) Then
          Mensaje "Usted NO está Autorizado para hacer movimientos" & Salto & _
                  "al Catálogo de Sub Clasificaciones"
          Exit Sub
       End If
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLUE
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
       Data1.Recordset.Find "NoSubClasificacion = " & KeyFind
    End If
    SwGraba = 0
    Estatus.Caption = ""
    Inicializa
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Validaciones para altas y cambios
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Valido Descripción de la Sub Clasificación
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir la Descripción de la Sub Clasificación"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Descripción Corta de la Sub Clasificación
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Debe de existir la Descripción CORTA de la Sub Clasificación"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido que NO exista la Descripción CORTA de la Sub Clasificación
       If Left(Campo(2).Text, 2) <> "**" Then
          If CortaANTERIOR <> Campo(2).Text Then
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                       "Corta = '" & Campo(2).Text & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                MensajeError "Descripción CORTA de la Sub Clasifiacación YA existente"
                Campo(2).Text = ""
                Campo(2).SetFocus
                Exit Sub
             End If
          End If
       End If
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido el Número de la Sub Clasificación
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de existir el Número de la Sub Clasificación"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido la Descripción Corta de la Sub Clasificación
                If Left(Campo(2).Text, 2) <> "**" Then
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                             "Corta = '" & Campo(2).Text & "'"
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      MensajeError "Descripción CORTA de la Sub Clasifiacación YA existente"
                      Campo(2).Text = ""
                      Campo(2).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Valido que no exista la Sub Clasificación
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                          "NoSubClasificacion = " & Val(Campo(0).Text)
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "Sub Clasificación YA existente"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Grabo Datos General
                   KeyFind = Val(Campo(0).Text)
                   Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, Corta, FechaAlta, FechaUM)" & _
                         "VALUES(" & Val(Left(Clasificacion.Text, 3)) & ", " & Val(Campo(0).Text) & ", '" & Campo(1).Text & "', '" & Campo(2).Text & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAECatalogoSubClasificaciones SET Descripcion = '" & Campo(1).Text & "', " & _
                                                                    "Corta = '" & Campo(2).Text & "', " & _
                                                                    "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                "WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " AND " & _
                                                                      "NoSubClasificacion = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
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
       Data1.Recordset.Find "NoSubClasificacion = " & KeyFind
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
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
Private Sub Otro_Click()
    If SwGraba <> 0 Then
       If Siono("Existe un Movimiento Pendiente" & Salto & "Desea Cancelarlo ? ") = False Then
          Exit Sub
       End If
    End If
    '----- Otra Clasificación
    Screen.MousePointer = 11
    '----- Lleno Tabla de Sub Clasificaciones por Clasificación Vacio
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Establezco Controles
    DesactivaIconos
    Inicializa
    Clasificacion.Enabled = True
    Ver.Enabled = True
    Otro.Enabled = False
    Estatus.Caption = ""
    SwGraba = 0
    Screen.MousePointer = 0
    KeyFind = 0
    Clasificacion.SetFocus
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
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub Ver_Click()
    '----- Cargo Sub Clasificaciones de una Clasificación
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " ORDER BY NoSubClasificacion"
    SqlALF = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Clasificacion.Text, 3)) & " ORDER BY Descripcion"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Establezco Controles
    Inicio
    Clasificacion.Enabled = False
    Ver.Enabled = False
    Otro.Enabled = True
    DesactivaCampos
    Screen.MousePointer = 0
    DataGrid1.SetFocus
End Sub
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Clasificacion.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Clasificacion.AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Clasificacion.ListIndex = 0
    Else
       SwERROR = 1
    End If
End Sub
