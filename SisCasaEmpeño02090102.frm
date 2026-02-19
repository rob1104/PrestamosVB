VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MJUtileriasVentasInventarioFisico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Utilerías: Ventas de Joyería: Inventario Físico"
   ClientHeight    =   6420
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9360
   Icon            =   "SisCasaEmpeño02090102.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   9360
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   6720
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
   Begin VB.Frame FCaptura 
      Height          =   735
      Left            =   60
      TabIndex        =   5
      Top             =   900
      Width           =   9255
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3540
         Picture         =   "SisCasaEmpeño02090102.frx":030A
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
         Left            =   2280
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
      Begin VB.Label LFecha 
         Caption         =   "Fecha de Inventario Físico: "
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   300
         Width           =   2895
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9360
      _ExtentX        =   16510
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
            Object.ToolTipText     =   "Confirmar Movimiento de Inventario de Físico"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   21
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   6720
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":3098
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":33B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":36CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":3FA6
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":4880
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":4B9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":5474
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":5D4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":6628
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":6A7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090102.frx":7354
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FDatos 
      Height          =   4755
      Left            =   60
      TabIndex        =   7
      Top             =   1620
      Width           =   9255
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   8340
         Picture         =   "SisCasaEmpeño02090102.frx":766E
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Eliminar Partidas de Movimientos de Inventario Físico"
         Top             =   1080
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   8340
         Picture         =   "SisCasaEmpeño02090102.frx":7978
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Agregar Partidas a Movimientos de Inventario Físico"
         Top             =   240
         Width           =   795
      End
      Begin MSDataGridLib.DataGrid Detalle 
         Bindings        =   "SisCasaEmpeño02090102.frx":7C82
         Height          =   4395
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   8115
         _ExtentX        =   14314
         _ExtentY        =   7752
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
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
         BeginProperty Column01 
            DataField       =   "Categoria"
            Caption         =   "Categoría"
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
            DataField       =   "NombreClasificacion"
            Caption         =   "Clasificación"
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
            MarqueeStyle    =   2
            ScrollBars      =   2
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1170.142
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   4305.26
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   2055.118
            EndProperty
         EndProperty
      End
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MJUtileriasVentasInventarioFisico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJUtileriasVentasInventarioFisico
'   ARCHIVO     : SisCasaEmpeño02090102.frm
'   FUNCION     : OPCIONES: JOYERIA: UTILERIAS: VENTAS: INVENTARIO FISICO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim FolioSiguiente As Long
Private Sub Agregar_Click()
    '----- Agrego Concepto de Movimiento de Inventario
    CantidadPASO = 0: NoCategoriaPASO = 0: NoClasificacionPASO = 0
    SWTipoCaptura = "FISICO"
    MJCapturaConceptosVentaJoyeria.LManual(1).Visible = False
    MJCapturaConceptosVentaJoyeria.LManual(2).Visible = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Visible = False
    MJCapturaConceptosVentaJoyeria.Campo(2).Visible = False
    MJCapturaConceptosVentaJoyeria.LCotizacion.Visible = False
    MJCapturaConceptosVentaJoyeria.TCotizacion.Visible = False
    MJCapturaConceptosVentaJoyeria.LSugerido.Visible = False
    MJCapturaConceptosVentaJoyeria.TSugerido.Visible = False
    MJCapturaConceptosVentaJoyeria.LManual(1).Enabled = False
    MJCapturaConceptosVentaJoyeria.LManual(2).Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(2).Enabled = False
    MJCapturaConceptosVentaJoyeria.LCotizacion.Enabled = False
    MJCapturaConceptosVentaJoyeria.TCotizacion.Enabled = False
    MJCapturaConceptosVentaJoyeria.LSugerido.Enabled = False
    MJCapturaConceptosVentaJoyeria.TSugerido.Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Text = "1"
    MJCapturaConceptosVentaJoyeria.Campo(2).Text = "N"
    MJCapturaConceptosVentaJoyeria.Titulo.Caption = "Captura de Movimiento de Inventario"
    MJCapturaConceptosVentaJoyeria.Show 1
    '----- Valido Captura
    If CantidadPASO <> 0 Then
       '----- Valido si ya Existe la Categoria y la Clasificación
       If ExisteCategoriaClasificacion(NoCategoriaPASO, NoClasificacionPASO) = "S" Then
          MensajeError "La Categoría y Clasificación de Joyería YA Existen Capturadas"
          Agregar.SetFocus
          Exit Sub
       End If
       '----- Valido que Categoría Afecte Inventario
       If SiAfectaInventarioJoyeria(NoCategoriaPASO) = "N" Then
          MensajeError "La Categoría Capturarda NO puede afectar el Inventario"
          Agregar.SetFocus
          Exit Sub
       End If
       '----- Obtengo siguiente número de movimiento
       MovPASO = DameConsecutivoSiguiente()
       '----- Inserto Movimiento en el Buffer
       Sql = "INSERT INTO DetallesJoyeriaBUFFER(Consecutivo, Cantidad, NoCategoriaJoyeria, Categoria, NoClasificacion, NombreClasificacion) " & _
             "VALUES(" & MovPASO & ", " & CantidadPASO & ", " & NoCategoriaPASO & ", '" & DameNombreCategoriaJoyeria(NoCategoriaPASO) & "', " & NoClasificacionPASO & ", '" & DameNombreClasificacionJoyeria(NoClasificacionPASO) & "')"
       SBUFFER.Execute (Sql)
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & MovPASO
       DoEvents
    End If
    Agregar.SetFocus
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
Private Sub Detalle_DblClick()
    If Datavacio(Data1.Recordset, "") = False Then
       HazCambioCantidad
    End If
End Sub
Private Sub Detalle_GotFocus()
    If Datavacio(Data1.Recordset, "") = True Then
       If Agregar.Enabled = True Then Agregar.SetFocus
       Exit Sub
    End If
End Sub
Private Sub Detalle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       If Datavacio(Data1.Recordset, "") = False Then
          HazCambioCantidad
       End If
    End If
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
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '*************************************************************************************************
                '*                                                                                               *
                '*     C O N F I R M A R    M O V I M I E N T O    D E    I N V E N T A R I O    F I S I C O     *
                '*                                                                                               *
                '*************************************************************************************************
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO hay partidas capturadas"
                   Fecha(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Movimiento de Inventario Físico
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   '----- Guardo Movimiento
                   Screen.MousePointer = 11
                   '----- Obtengo Folio Siguiente
                   FolioSiguiente = DameNumeroFolioInventarioFisico(NoSucursalGLOBAL, Format(Fecha(0).Text, "yyyymmdd"))
                   '----- Guardo Movimiento de Inventario de Joyería Físico
                   GuardoDetalle NoSucursalGLOBAL, FolioSiguiente
                   Screen.MousePointer = 0
                   '----- Imprimo Ticket
                   If ConTICKET = "SI" Then
                      ImprimeTicketMovimiento FolioSiguiente
                   End If
                   '----- Mensaje Final
                   MBMuestraFolio.TFolio.Caption = "Nuevo  F o l i o"
                   MBMuestraFolio.LFolio.Caption = FolioSiguiente
                   MBMuestraFolio.Show 1
                End If
                Limpiar
                Fecha(0).SetFocus
                
           Case Is = 2
                '**************************************
                '*                                    *
                '*     L I M P I A R    D A T O S     *
                '*                                    *
                '**************************************
                Limpiar
                Fecha(0).SetFocus
                
           Case Is = 3
                '*********************
                '*                   *
                '*     S A L I R     *
                '*                   *
                '*********************
                Unload Me
    End Select
End Sub
Private Sub Quitar_Click()
    '----- Quitar Movimiento de Detalle
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Categoría: " & Data1.Recordset!Categoria & Salto & "Clasificación: " & Data1.Recordset!NombreClasificacion & Salto & Salto & "Desea Eliminar esta Categoría y Clasificación ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
       End If
    End If
    Detalle.SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar Movimiento de Inventario Físico
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM DetallesJoyeriaBUFFER")
    '----- Inicializo Detalle de Captura
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub HazCambioCantidad()
    '----- Proceso para Cambiar Concepto del Detalle de un Movimiento de Inventario
    CantidadPASO = Data1.Recordset!Cantidad
    NoCategoriaPASO = Data1.Recordset!NoCategoriaJoyeria
    NoClasificacionPASO = Data1.Recordset!NoClasificacion
    SWTipoCaptura = "FISICO"
    MJCapturaConceptosVentaJoyeria.LManual(1).Visible = False
    MJCapturaConceptosVentaJoyeria.LManual(2).Visible = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Visible = False
    MJCapturaConceptosVentaJoyeria.Campo(2).Visible = False
    MJCapturaConceptosVentaJoyeria.LCotizacion.Visible = False
    MJCapturaConceptosVentaJoyeria.LManual(1).Enabled = False
    MJCapturaConceptosVentaJoyeria.LManual(2).Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(2).Enabled = False
    MJCapturaConceptosVentaJoyeria.LCotizacion.Enabled = False
    MJCapturaConceptosVentaJoyeria.Campo(1).Text = "1"
    MJCapturaConceptosVentaJoyeria.Campo(2).Text = "N"
    MJCapturaConceptosVentaJoyeria.Titulo.Caption = "Captura de Movimiento de Inventario"
    MJCapturaConceptosVentaJoyeria.Show 1
    If CantidadPASO <> 0 Then
       '----- Valido si ya Existe la Categoria y la Clasificación
       If ExisteCategoriaClasificacion(NoCategoriaPASO, NoClasificacionPASO) = "S" Then
          MensajeError "La Categoría y Clasificación de Joyería YA Existen Capturadas"
          Agregar.SetFocus
          Exit Sub
       End If
       '----- Valido que Categoría Afecte Inventario
       If SiAfectaInventarioJoyeria(NoCategoriaPASO) = "N" Then
          MensajeError "La Categoría Capturarda NO puede afectar el Inventario"
          Agregar.SetFocus
          Exit Sub
       End If
       '----- Conservo Valores de Movimiento
       MovPASO = Data1.Recordset!Consecutivo
       '----- Actualizo Cantidad
       Sql = "UPDATE DetallesJoyeriaBUFFER SET Cantidad = " & CantidadPASO & ", " & _
                                              "NoCategoriaJoyeria = " & NoCategoriaPASO & ", " & _
                                              "NoClasificacion = " & NoClasificacionPASO & ", " & _
                                              "Categoria = '" & DameNombreCategoriaJoyeria(NoCategoriaPASO) & "', " & _
                                              "NombreClasificacion = '" & DameNombreClasificacionJoyeria(NoClasificacionPASO) & "' " & _
                                              "WHERE Consecutivo = " & MovPASO
       SBUFFER.Execute (Sql)
       '----- Refresco Grid
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro cambiado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & MovPASO
       DoEvents
       Detalle.SetFocus
    End If
End Sub
Private Sub GuardoDetalle(S As Integer, F As Long)
    '----- Guardo Movimiento a Inventario de Joyería Físico
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Datos
             Sql = "INSERT INTO SICAEInventarioFisicoJoyeria(NoSucursal, Fecha, Folio, Consecutivo, NoCategoriaJoyeria, NoClasificacion, Cantidad) " & _
                   "VALUES(" & S & ", '" & Format(Fecha(0).Text, "yyyymmdd") & "', " & F & ", " & D2!Consecutivo & ", " & D2!NoCategoriaJoyeria & ", " & D2!NoClasificacion & ", " & D2!Cantidad & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub ImprimeTicketMovimiento(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("INVENTARIO FISICO", 20)
    Printer.Print " " + AjustaCentro(" DE VENTAS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " FECHA: " + Format(Fecha(0).Text, "dd-mmm-yyyy")
    Printer.Print " "
    Printer.Print "   CANT.  CATEGORIA Y CLASIF. "
    Printer.Print " -------- --------------------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Imprimo Detalle
             Printer.Print " " + AjustaDer(Format(D3!Cantidad, "####0.00"), 8) + " " + Left(D3!Categoria, 17) + " " + Left(D3!NombreClasificacion, 2)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " ______________________________"
    Printer.Print " " + AjustaCentro(UsuarioGLOBAL, 30)
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
