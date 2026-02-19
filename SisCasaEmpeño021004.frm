VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MECapturaInventarioFisico 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Captura de Inventario Físico"
   ClientHeight    =   8880
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12420
   Icon            =   "SisCasaEmpeño021004.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8880
   ScaleWidth      =   12420
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Grabando 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   3360
      ScaleHeight     =   1035
      ScaleWidth      =   3555
      TabIndex        =   12
      Top             =   9660
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "Grabando Datos, Espere un Momento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   735
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   3255
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   60
      TabIndex        =   8
      Top             =   900
      Width           =   12315
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   2760
         Picture         =   "SisCasaEmpeño021004.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton Ver 
         Caption         =   "&Ver"
         Height          =   795
         Left            =   10680
         Picture         =   "SisCasaEmpeño021004.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Ver Productos"
         Top             =   540
         Width           =   735
      End
      Begin VB.CommandButton Otro 
         Caption         =   "&Cambiar"
         Height          =   795
         Left            =   11460
         Picture         =   "SisCasaEmpeño021004.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Cambiar de Proveedor, Clasificación y Sub Clasificación"
         Top             =   540
         Width           =   735
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   3
         Top             =   960
         Width           =   9075
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   2
         Top             =   600
         Width           =   9075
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
         TabIndex        =   11
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   660
         Width           =   1635
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   900
      Top             =   9660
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
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   12420
      _ExtentX        =   21908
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
      Left            =   300
      Top             =   9660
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
            Picture         =   "SisCasaEmpeño021004.frx":0C28
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":1502
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":181C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":1B36
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":1E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":216A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":2484
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":279E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":2AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":3392
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021004.frx":37E4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "SisCasaEmpeño021004.frx":3AFE
      Height          =   6435
      Left            =   60
      TabIndex        =   6
      Top             =   2400
      Width           =   12315
      _ExtentX        =   21722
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "NoCodigo"
         Caption         =   "Código"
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
      BeginProperty Column02 
         DataField       =   "Cantidad"
         Caption         =   "Cantidad"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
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
            ColumnWidth     =   1620.284
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   8565.166
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1470.047
         EndProperty
      EndProperty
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
Attribute VB_Name = "MECapturaInventarioFisico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaInventarioFisico
'   ARCHIVO     : SisCasaEmpeño021004.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: INVENTARIO FISICO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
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
    If KeyAscii = 13 And Index = 0 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
       Ver.SetFocus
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
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    '----- Inicializo Valores
    SwGraba = 0
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    SqlNUL = "SELECT * FROM MovimientosBUFFER WHERE NoCodigo = 0 ORDER BY NoCodigo"
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '----- Valido si hay Movimientos pendientes antes de salir
    If SwGraba <> 0 Then
       If Siono("Existen Cambios Pendientes" & Salto & "Desea Cancelarlos ? ") = False Then
          Cancel = True
       End If
    End If
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Se pasan Cambios a Inventario Físico
    If Siono("Desea Guardar los Cambios efectuados ? ") = True Then
       If Datavacio(Data1.Recordset, "") = False Then
          '----- Despliego Grabando
          Grabando.Left = ((Me.width - Grabando.width) / 2) - 50
          Grabando.Top = ((Me.height - Grabando.height) / 2) - 550
          Grabando.Visible = True
          '----- Elimino Inventario Físico Actual
          Screen.MousePointer = 11
          DoEvents
          Sql = "DELETE FROM SICAEInventarioFisico WHERE FechaInventario = '" & Format(Fecha.Text, "yyyymmdd") & "' AND " & _
                                                        "NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                        "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text)
          SCONEXION.Execute (Sql)
          '----- Actualizo Inventario Físico
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoCodigo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             While Not D1.EOF
                   '----- Inserto Productos Inventariados
                   Sql = "INSERT INTO SICAEInventarioFisico(FechaInventario, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, FechaAlta) " & _
                         "VALUES('" & Format(Fecha.Text, "yyyymmdd") & "', " & D1!NoClasificacion & ", " & D1!NoSubClasificacion & ", " & D1!NoCodigo & ", " & D1!Cantidad & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
                   '----- Siguiente Registro
                   D1.MoveNext
             Wend
          End If
       End If
    Else
       DataGrid1.SetFocus
       Exit Sub
    End If
    '----- Lleno Tabla de Captura Vacia
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Establezco Controles
    Datos(0).Enabled = True
    Datos(1).Enabled = True
    Ver.Enabled = True
    Fecha.Enabled = True
    CatFechas.Enabled = True
    Grabando.Visible = False
    SwGraba = 0
    Screen.MousePointer = 0
    Fecha.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Otro_Click()
    If SwGraba <> 0 Then
       If Siono("Existen Cambios Pendientes" & Salto & "Desea Cancelarlos ? ") = False Then
          Exit Sub
       End If
    End If
    '----- Cambiar de Fecha de Inventario Físico
    Screen.MousePointer = 11
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Establezco Controles
    Datos(0).Enabled = True
    Datos(1).Enabled = True
    Ver.Enabled = True
    Fecha.Enabled = True
    CatFechas.Enabled = True
    SwGraba = 0
    Screen.MousePointer = 0
    Fecha.SetFocus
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
    Screen.MousePointer = 11
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    '----- Cargo Productos del Inventario Físico
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEInventarioFisico.FechaInventario, SICAEInventarioFisico.NoClasificacion, SICAEInventarioFisico.NoSubClasificacion, SICAEInventarioFisico.NoCodigo, SICAECatalogoProductos.Descripcion, SICAEInventarioFisico.Cantidad " & _
          "FROM SICAEInventarioFisico " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEInventarioFisico.NoCodigo = SICAECatalogoProductos.NoCodigo) AND " & _
                                               "(SICAEInventarioFisico.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) AND " & _
                                               "(SICAEInventarioFisico.NoClasificacion = SICAECatalogoProductos.NoClasificacion) " & _
          "WHERE SICAEInventarioFisico.FechaInventario = '" & Format(Fecha.Text, "yyyymmdd") & "' AND " & _
                "SICAEInventarioFisico.NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                "SICAEInventarioFisico.NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " " & _
          "ORDER BY SICAEInventarioFisico.NoCodigo"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Se Cargan Productos Existentes
       While Not D1.EOF
             '----- Inserto Producto
             Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, Cantidad, NoClasificacion, NoSubClasificacion) " & _
                   "VALUES(" & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!Cantidad & ", " & D1!NoClasificacion & ", " & D1!NoSubClasificacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       '----- Agrego Productos que no hayan sido tomados en el inventario original
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                        "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " " & _
                                                  "ORDER BY NoCodigo"
       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = False Then
          While Not D2.EOF
                '----- Verifico si ya existe el Producto
                Set D3 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEInventarioFisico WHERE NoClasificacion = " & D2!NoClasificacion & " AND " & _
                                                                "NoSubClasificacion = " & D2!NoSubClasificacion & " AND " & _
                                                                "NoCodigo = " & D2!NoCodigo
                D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D3, "") = True Then
                   '----- Inserto Producto por no existir en Inventario Físico
                   Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, Cantidad, NoClasificacion, NoSubClasificacion) " & _
                         "VALUES(" & D2!NoCodigo & ", '" & D2!Descripcion & "', 0, " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ")"
                   SBUFFER.Execute (Sql)
                End If
                '----- Siguiente Registro
                D2.MoveNext
          Wend
       End If
    Else
       '----- Se Toman todos los Productos del Catálogo porque no hay Inventario en esa Fecha
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                        "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " " & _
                                                  "ORDER BY NoCodigo"
       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = False Then
          While Not D2.EOF
                '----- Inserto Producto por primera Vez
                Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, Cantidad, NoClasificacion, NoSubClasificacion) " & _
                      "VALUES(" & D2!NoCodigo & ", '" & D2!Descripcion & "', 0, " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ")"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D2.MoveNext
          Wend
       End If
    End If
    '----- Refresco Datos del Grid de Captura
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoCodigo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D2
    Screen.MousePointer = 0
    '----- Establezco Controles
    Datos(0).Enabled = False
    Datos(1).Enabled = False
    Ver.Enabled = False
    Fecha.Enabled = False
    CatFechas.Enabled = False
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
       Datos(0).Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " " & _
                                                        "ORDER BY Descripcion"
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
Private Sub HazCambioCantidad()
    '----- Proceso para Cambiar el Precio y el Costo
    If Datavacio(Data1.Recordset, "") = False Then
       If SwGraba <> 0 Then
          CodigoPASO = Data1.Recordset!NoCodigo
          CantidadPASO = Data1.Recordset!Cantidad
          MECapturaCantidad.Titulo.Caption = Data1.Recordset!Descripcion
          DoEvents
          MECapturaCantidad.Show 1
          DoEvents
          Screen.MousePointer = 11
          If CodigoPASO <> 0 Then
             '----- Actualizo Código de Producto
             Sql = "UPDATE MovimientosBUFFER SET Cantidad = " & CantidadPASO & " " & _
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
             Sendkeys "{Down}"
          End If
          DataGrid1.SetFocus
          Screen.MousePointer = 0
       End If
    End If
End Sub
