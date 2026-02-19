VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MMCapturaCompraOroPlata 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ORO Y PLATA - Opciones: Compra de Oro y Plata"
   ClientHeight    =   8910
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12045
   Icon            =   "SisCasaEmpeño021201.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   12045
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   840
      Top             =   9120
      Width           =   2295
      _ExtentX        =   4048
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
   Begin VB.Frame FBoleta 
      Height          =   7275
      Left            =   60
      TabIndex        =   8
      Top             =   1620
      Width           =   11955
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   11040
         Picture         =   "SisCasaEmpeño021201.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Agregar Concepto"
         Top             =   300
         Width           =   795
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   11040
         Picture         =   "SisCasaEmpeño021201.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Eliminar Concepto"
         Top             =   1200
         Width           =   795
      End
      Begin MSDataGridLib.DataGrid Detalle 
         Bindings        =   "SisCasaEmpeño021201.frx":091E
         Height          =   6195
         Left            =   180
         TabIndex        =   2
         Top             =   300
         Width           =   10755
         _ExtentX        =   18971
         _ExtentY        =   10927
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   2
         RowHeight       =   18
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
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
         BeginProperty Column00 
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
         BeginProperty Column01 
            DataField       =   "Ley"
            Caption         =   "Ley"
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
            DataField       =   "Precio"
            Caption         =   "Precio"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Gramos"
            Caption         =   "Gramos"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Total"
            Caption         =   "Total"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   2
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            ScrollBars      =   2
            Locked          =   -1  'True
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   5385.26
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   915.024
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1214.929
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1035.213
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1574.929
            EndProperty
         EndProperty
      End
      Begin VB.Label LTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   555
         Left            =   8580
         TabIndex        =   9
         Top             =   6600
         Width           =   2355
      End
      Begin VB.Label Label5 
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   6840
         TabIndex        =   10
         Top             =   6720
         Width           =   2235
      End
   End
   Begin VB.Frame FFolio 
      Height          =   735
      Left            =   60
      TabIndex        =   5
      Top             =   900
      Width           =   11955
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   10320
         TabIndex        =   1
         Top             =   240
         Width           =   1515
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   3000
         TabIndex        =   0
         Top             =   240
         Width           =   5775
      End
      Begin VB.Label Label1 
         Caption         =   "No. Bolsa del Día:"
         Height          =   195
         Left            =   8940
         TabIndex        =   13
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label Label3 
         Caption         =   "Cliente:"
         Height          =   195
         Left            =   2400
         TabIndex        =   12
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label LFechaPago 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   780
         TabIndex        =   11
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   915
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   12045
      _ExtentX        =   21246
      _ExtentY        =   1535
      ButtonWidth     =   3254
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Guardar Compra de Oro y Plata"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":0932
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":120C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":1526
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":1840
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":1B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":1E74
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":218E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":24A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":27C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":309C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":33B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":3C90
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":3FAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":42C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":4B9E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":4EB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":51D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":5624
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021201.frx":5EFE
            Key             =   ""
         EndProperty
      EndProperty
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
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MMCapturaCompraOroPlata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MMCapturaCompraOroPlata
'   ARCHIVO     : SisCasaEmpeño021201.frm
'   FUNCION     : OPCIONES: ORO Y PLATA: COMPRA DE ORO Y PLATA
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim SWCambiar As Boolean
Dim FolioSiguiente As Long
Private Sub Agregar_Click()
    '----- Agregar Conceptos
    VarPaso1 = 0: VarPaso2 = 0: VarPaso3 = 0: VarPaso4 = 0: VarPaso5 = 0: VarPaso6 = "": VarPaso7 = 0
    MMCapturaOroPlata.Show 1
    '----- Valido Captura
    If VarPaso1 <> 0 Then
       '----- Obtengo siguiente número de movimiento
       MovPASO = DameConsecutivoSiguienteOroPlata()
       '----- Inserto Movimiento en el Buffer
       Sql = "INSERT INTO CompraMonedasBUFFER(Consecutivo, NoTipo, Descripcion, Ley, Precio, Gramos, Total, CantidadMonedas) " & _
             "VALUES(" & MovPASO & ", " & VarPaso1 & ", '" & VarPaso6 & "', " & VarPaso2 & ", " & VarPaso3 & ", " & VarPaso4 & ", " & VarPaso5 & ", " & VarPaso7 & ")"
       SBUFFER.Execute (Sql)
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & MovPASO
       DoEvents
       CalculaTotales
       SWCambiar = True
    End If
    Agregar.SetFocus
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
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Detalle_DblClick()
    HazCambioCantidad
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
       HazCambioCantidad
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dd-mmm-yyyy")
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 9
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido que haya Cliente
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de Existir el Nombre del Cliente"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que al menos haya un Concepto Capturado
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO Existe ningún Concepto Capturado"
                   Agregar.SetFocus
                   Exit Sub
                End If
                '----- Aceptar Pago
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Obtegno Número de Remisión Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteMoneda(NoSucursalGLOBAL)
                   '----- Guardo Datos Generales
                   Sql = "INSERT INTO SICAEOroPlataGeneral(NoSucursal, Folio, FechaMovimiento, Cliente, NoBolsa, Total, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuarioSalida, FechaSalida, HoraSalida, Caja, HoraMovimiento) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Trim(Campo(0).Text) & "', " & Val(Campo(1).Text) & ", " & Val(StripString(LTotal.Caption)) & ", 'V', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', 0, ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Detalle
                   GuardoDetalleCompra NoSucursalGLOBAL, FolioSiguiente
                   Screen.MousePointer = 0
                   '----- Captura Denominación de BILLETE / MONEDA
                   CantidadImportePASO = Val(Format(LTotal.Caption, "00000000000000.00"))
                   MensajePASO = "SI"
                   NoCajaPASO = NumeroCAJA
                   ProvienePASO = "COMPRA DE ORO Y PLATA"
                   TipoPASO = "SALIDA"
                   SignoPASO = "-"
                   FolioMovimientoPASO = FolioSiguiente
                   PagoPASO = 0
                   CambioPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                   MBCapturaDenominacion.LImporte.Caption = LTotal.Caption
                   MBCapturaDenominacion.Show 1
                   DoEvents
                   '----- Impresión del Ticket
                   If ConTICKET = "SI" Then
                      ImprimeTicketOroPlata FolioSiguiente
                   End If
                End If
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
           
           Case Is = 3
                '----- Salir
                Unload Me
    End Select
End Sub
Private Sub Quitar_Click()
    '----- Eliminar Concepto
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Concepto: " & Data1.Recordset!Descripcion & Salto & Salto & "Desea Eliminar esta Partida ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
          CalculaTotales
       End If
    End If
    Detalle.SetFocus
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Campo(0).Text = ""
    Campo(1).Text = "0"
    LTotal.Caption = "$0.00"
    SWCambiar = False
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM CompraMonedasBUFFER")
    '----- Inicializo Detalle de Captura
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CalculaTotales()
    '----- Inicializo Valores
    VTotal = 0
    '----- Calculo Totales del Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT Sum(Total) AS STotal FROM CompraMonedasBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       VTotal = IIf(IsNull(D2!STotal), 0, D2!STotal)
    End If
    '----- Actualizo Valores
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    DoEvents
End Sub
Private Sub HazCambioCantidad()
    '----- Proceso para Cambiar Concepto del Detalle de una Venta
    If SWCambiar = True Then
       If Datavacio(Data1.Recordset, "") = False Then
          VarPaso1 = Data1.Recordset!NoTipo
          VarPaso2 = Data1.Recordset!Ley
          VarPaso3 = Data1.Recordset!Precio
          VarPaso4 = Data1.Recordset!Gramos
          VarPaso5 = Data1.Recordset!Total
          VarPaso6 = Data1.Recordset!Descripcion
          VarPaso7 = Data1.Recordset!CantidadMonedas
          MMCapturaOroPlata.Show 1
          If VarPaso1 <> 0 Then
             Screen.MousePointer = 11
             '----- Conservo Valores de Moviento
             MovPASO = Data1.Recordset!Consecutivo
             '----- Actualizo Cantidad
             Sql = "UPDATE CompraMonedasBUFFER SET NoTipo = " & VarPaso1 & ", " & _
                                                  "Ley = " & VarPaso2 & ", " & _
                                                  "Precio = " & VarPaso3 & ", " & _
                                                  "Gramos = " & VarPaso4 & ", " & _
                                                  "Total = " & VarPaso5 & ", " & _
                                                  "Descripcion = '" & VarPaso6 & "', " & _
                                                  "CantidadMonedas = '" & VarPaso7 & "' " & _
                                                  "WHERE Consecutivo = " & MovPASO
             SBUFFER.Execute (Sql)
             '----- Refresco Grid
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
             D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
             Set Data1.Recordset = D1
             '----- Posiciono último registro cambiado
             Data1.Recordset.MoveFirst
             Data1.Recordset.Find "Consecutivo = " & MovPASO
             DoEvents
             CalculaTotales
             Detalle.SetFocus
             Screen.MousePointer = 0
          End If
       End If
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Movimiento
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub GuardoDetalleCompra(S As Integer, F As Long)
    '----- Guardo Detalle de la Compra de OroPlata
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Compra de Oro y Plata
             Sql = "INSERT INTO SICAEOroPlataDetalle(NoSucursal, Folio, Consecutivo, NoTipo, Ley, Precio, CantidadMonedas, Gramos, Total, Estatus) " & _
                   "VALUES(" & S & ", " & F & ", " & D2!Consecutivo & ", " & D2!NoTipo & ", " & D2!Ley & ", " & D2!Precio & ", " & D2!CantidadMonedas & ", " & D2!Gramos & ", " & D2!Total & ", 'V')"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub ImprimeTicketOroPlata(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("COMPRA DE", 20)
    Printer.Print " " + AjustaCentro("ORO Y PLATA ", 20)
    Printer.Print " ===================="
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " " + AjustaIzq(Campo(0).Text, 30)
    Printer.Print " No. Bolsa: " & Campo(1).Text
    Printer.Print " "
    Printer.FontSize = 7
    Printer.Print "  GRAMOS          CONCEPTO         IMPORTE  "
    Printer.Print " -------- ----------------------- ----------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM CompraMonedasBUFFER ORDER BY Consecutivo"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Imprimo Detalle
             Printer.Print " " + AjustaDer(Format(D3!Gramos, "##0.00"), 8) + " " + AjustaIzq(Trim(D3!Descripcion) & " " & D3!Ley, 23) + " " + AjustaDer(Format(D3!Total, "$##,##0.00"), 10)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    Printer.Print "                                  ----------"
    Printer.Print "                           TOTAL: " + AjustaDer(LTotal.Caption, 10)
    '----- Pago Recibido
    Printer.FontSize = 10
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(Campo(0).Text), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

