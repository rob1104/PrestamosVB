VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBUtileriasCancelacionesMovimientosDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cancelaciones: Dólares"
   ClientHeight    =   7485
   ClientLeft      =   2580
   ClientTop       =   1200
   ClientWidth     =   10875
   ClipControls    =   0   'False
   Icon            =   "SisCasaEmpeño0208010608.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   7485
   ScaleWidth      =   10875
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Datos 
      Height          =   6555
      Left            =   0
      TabIndex        =   3
      Top             =   900
      Width           =   10875
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "SisCasaEmpeño0208010608.frx":030A
         Height          =   5775
         Left            =   120
         TabIndex        =   7
         Top             =   660
         Width           =   10635
         _ExtentX        =   18759
         _ExtentY        =   10186
         _Version        =   393216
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
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "Folio"
            Caption         =   "Folio"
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
            DataField       =   "Usuario"
            Caption         =   "Usuario"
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
            DataField       =   "Movimiento"
            Caption         =   "Tipo Movimiento"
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
            DataField       =   "CantidadDolares"
            Caption         =   "Cantidad de Dólares"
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
            DataField       =   "TipoCambioPromedio"
            Caption         =   "Tipo de Cambio"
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
         BeginProperty Column05 
            DataField       =   "CantidadPesos"
            Caption         =   "Cantidad Pesos"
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
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1289.764
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2970.142
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   1604.976
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1574.929
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1049.953
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1560.189
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3120
         Picture         =   "SisCasaEmpeño0208010608.frx":031E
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
         Left            =   1860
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
         Caption         =   "Fecha de Movimiento:"
         Height          =   255
         Index           =   0
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   2295
      End
      Begin VB.Label LFechaCancelacion 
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
         Left            =   5580
         TabIndex        =   4
         Top             =   240
         Width           =   5175
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Cancelación:"
         Height          =   195
         Left            =   3780
         TabIndex        =   5
         Top             =   300
         Width           =   2175
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   840
      Top             =   7980
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   7920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   16
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":0628
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":0F02
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":121C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":1536
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":1850
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":1B6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":1E84
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":219E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":24B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":2D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":602A
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":6C9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":6FB4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":72CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":75E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010608.frx":7A3A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10875
      _ExtentX        =   19182
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Cancela Dólares"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasCancelacionesMovimientosDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCancelacionesMovimientosDolares
'   ARCHIVO     : SisCasaEmpeño0208010608.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CANCELACIONES: DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VFolio As Long
Dim VTipoMovimiento As String
Dim VCantidadDolares As Double
Dim VCantidadPesos As Double
Dim VTipoCambioPromedio As Double
Dim VImporteRecibido As Double
Private Sub CatFechas_Click(Index As Integer)
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
        Fecha(Index).SetFocus
        Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Fecha(Index).Enabled = True
    Fecha(Index).SetFocus
    Sendkeys "{Tab}"
    '----- Cargo Movimientos Normales
    Movimientos
    DataGrid1.SetFocus
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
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
       If Index = 0 Then
          '----- Cargo Movimientos Normales
          Movimientos
          DataGrid1.SetFocus
       End If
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
    '----- Determino Fecha de Cancelación
    LFechaCancelacion.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Inicializo Valores
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Cargo Movimientos Normales
    Movimientos
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
            Case Is = 1  '----- Cancelar Folio
                 CancelarFolio
            Case Is = 2  '----- Salir
                 Unload Me
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
            Case Is = 1  '----- Cancelar Folio
                 Opciones_Click 1
            Case Is = 2  '----- Salir
                 Opciones_Click 2
    End Select
End Sub
Private Sub Movimientos()
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM DolaresBUFFER")
    '----- Cargo Movimientos del Día
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Fecha = '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Inserto Buffer
             Sql = "INSERT INTO DolaresBUFFER(Folio, Usuario, Movimiento, CantidadDolares, CantidadPesos, TipoCambioPromedio, ImporteRecibido, Fecha) " & _
                   "VALUES(" & D1!Folio & ", '" & DameUsuario(D1!NoUsuario) & "', '" & IIf(D1!TipoMovimiento = 1, "COMPRA", "VENTA") & "', " & D1!CantidadDolares & ", " & D1!CantidadPesos & ", " & D1!TipoCambioPromedio & ", " & D1!ImporteRecibido & ", '" & D1!Fecha & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Asigno Datos al Grid
    Sql = "SELECT * FROM DolaresBUFFER ORDER BY Folio"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
End Sub
Private Sub CancelarFolio()
    If Datavacio(Data1.Recordset, "") = False Then
       '----- Obtengo Datos del Folio
       VFolio = Data1.Recordset!Folio
       VTipoMovimiento = Data1.Recordset!Movimiento
       VCantidadDolares = Data1.Recordset!CantidadDolares
       VCantidadPesos = Data1.Recordset!CantidadPesos
       VTipoCambioPromedio = Data1.Recordset!TipoCambioPromedio
       VImporteRecibido = Data1.Recordset!ImporteRecibido
       VFecha = Data1.Recordset!Fecha
       '----- Valido Cierre Diario
       If ValidaCierre(VFecha) = "SI" Then
          Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
          Fecha(0).SetFocus
          Exit Sub
       End If
       '----- Valido que Fecha de Movimiento sea Hoy
       If Val(VFecha) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
          '----- Obtengo Días hacia atrás
          Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4))
          '----- Solicito Número de Cancelación
          Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Cancelación" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Cancelación", "")
          '----- Valido si Cancelaron o es menor de la Longitud Definida
          If Len(Trim(Autorizacion)) <> 19 Then
             Mensaje "Número de Autorización para Cancelación Inválido" & Salto & Salto & _
                     "Por Favor intente de Nuevo"
             Fecha(0).SetFocus
             Exit Sub
          End If
          '----- Obtengo Número de Autorización
          Numero1 = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
          Numero2 = NumeroFolio(Trim(Str(VFolio)))
          '----- Dias de Cancelación
          Numero3 = Mid(Autorizacion, 15, 1) + Mid(Autorizacion, 17, 1)
          '----- Número de Sucursal Real
          Numero4 = Format(NoSucursalGLOBAL, "000")
          '----- Número de Sucursal Capturada
          Numero7 = Mid(Autorizacion, 4, 1) + Mid(Autorizacion, 8, 1) + Mid(Autorizacion, 19, 1)
          '----- Número de Folio Capturado
          Numero8 = Mid(Autorizacion, 14, 1) + Mid(Autorizacion, 16, 1) + Mid(Autorizacion, 18, 1) + Mid(Autorizacion, 5, 1) + Mid(Autorizacion, 12, 1)
          Numero5 = Mid(Numero1, 1, 3) + Mid(Numero4, 1, 1) + Mid(Numero2, 4, 1) + "-" + _
                    Mid(Numero1, 4, 3) + Mid(Numero4, 2, 1) + Mid(Numero1, 7, 1) + Mid(Numero2, 5, 1) + "-" + _
                    Mid(Numero2, 1, 1) + Mid(Numero3, 1, 1) + Mid(Numero2, 2, 1) + Mid(Numero3, 2, 1) + Mid(Numero2, 3, 1) + Mid(Numero4, 3, 1)
          '----- Valido Días de Cancelación
          If Numero6 > Val(Numero3) Then
             Mensaje "La Cantidad de Días para Cancelar es MAYOR que la Autorizada: " & Numero6 & Salto & Salto & _
                     "Cancelación NO Procede"
             Fecha(0).SetFocus
             Exit Sub
          End If
          '----- Valido Número de Sucursal
          If Val(Numero4) <> Val(Numero7) Then
             Mensaje "Número de Sucursal de Autorización Inválida: " & Val(Numero7) & Salto & Salto & _
                     "Cancelación NO Procede"
             Fecha(0).SetFocus
             Exit Sub
          End If
          '----- Valido Número de Folio
          If Val(Numero2) <> Val(Numero8) Then
             Mensaje "Número de Folio a Cancelar Inválido" & Salto & Salto & _
                     "Cancelación NO Procede"
             Fecha(0).SetFocus
             Exit Sub
          End If
          '----- Valido Número de Autorización
          If Trim(Numero5) <> Trim(Autorizacion) Then
             Mensaje "Número de Autorización Inválido" & Salto & Salto & _
                     "Cancelación NO Procede"
             Fecha(0).SetFocus
             Exit Sub
          End If
       End If
       '----- Pido Autorización para Cancelar Movimientos de Dólares
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación de Dólares"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Cancelar Movimientos de Dólares"
          DataGrid1.SetFocus
          Exit Sub
       End If
       '----- Captura de Movimientos de Cancelación
       MotivoPASO = "*"
       MBCapturaMotivos.Titulo.Caption = "MOTIVO DE CANCELACION"
       MBCapturaMotivos.Show 1
       If MotivoPASO = "*" Then
          DataGrid1.SetFocus
          Exit Sub
       End If
       '----- Mensaje de Aceptación de Cancelación
       SwESCAPE = False
       MBMuestraDolares.Caption = "    SICAE - BOLETAS - Cancelación de Dólares"
       MBMuestraDolares.Label4.FontSize = 35
       MBMuestraDolares.Label4.Caption = "CANCELACION DE " & Trim(VTipoMovimiento) & " DE DOLARES"
       MBMuestraDolares.Label5.FontSize = 35
       MBMuestraDolares.Label5.Caption = "FOLIO " & VFolio
       MBMuestraDolares.LTotal.FontSize = 30
       MBMuestraDolares.LTotal.Caption = "IMPORTE: " & Format(VCantidadDolares, "$###,#0.00")
       MBMuestraDolares.Show 1
       DoEvents
       If SwESCAPE = True Then
          '----- Cancelo Movimiento
          Sql = "UPDATE SICAEDolares SET Estatus = 'C', " & _
                                        "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                        "MotivoCancelacion = '" & MotivoPASO & "', " & _
                                        "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                        "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & VFolio & " AND " & _
                                              "Estatus = 'A'"
          SCONEXION.Execute (Sql)
          '----- Imprimo Ticket
          If ConTICKET = "SI" Then
             ImprimeTicketDolaresCancelacion VFolio
          End If
       End If
    Else
       Mensaje "NO Existen Movimientos en Pantalla"
    End If
    '----- Refresco Grid
    Movimientos
    DataGrid1.SetFocus
End Sub
Private Sub ImprimeTicketDolaresCancelacion(F As Long)
    '----- Impresión de Tickets de Cancelaciones de Dólares
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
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
    Printer.Print " " + AjustaCentro("CANCELACION DE", 20)
    If VTipoMovimiento = "COMPRA" Then
       Printer.Print " " + AjustaCentro("COMPRA DE DOLARES ", 20)
    Else
       Printer.Print " " + AjustaCentro("VENTA DE DOLARES ", 20)
    End If
    Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO  " & F, 16)
    Printer.FontBold = False: Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print "------------------------------"
    Printer.FontSize = 9
    If VTipoMovimiento = "COMPRA" Then
       Printer.Print " DOLARES RECIBIDOS: " + AjustaDer(Format(VCantidadDolares, "###,##0.00"), 11)
       Printer.Print " IMPORTE ENTREGADO: " + AjustaDer(Format(VCantidadPesos, "$###,##0.00"), 11)
       Printer.Print " TIPO DE CAMBIO   : " + AjustaDer(Format(VTipoCambioPromedio, "$###,##0.00"), 11)
    Else
       Printer.Print " CANTIDAD DOLARES: " + AjustaDer(Format(VCantidadDolares, "###,##0.00"), 11)
       Printer.Print " TIPO DE CAMBIO  : " + AjustaDer(Format(VTipoCambioPromedio, "$###,##0.00"), 11)
    End If
    Printer.FontSize = 10
    Printer.Print "------------------------------"
    If VTipoMovimiento = "VENTA" Then
       Printer.FontSize = 9
       Printer.Print " TOTAL A PAGAR   : " + AjustaDer(Format(VCantidadPesos, "$###,##0.00"), 11)
       Printer.Print " SU PAGO         : " + AjustaDer(Format(VImporteRecibido, "$###,##0.00"), 11)
       Printer.Print " CAMBIO          : " + AjustaDer(Format(VImporteRecibido - VCantidadPesos, "$###,##0.00"), 11)
       Printer.FontSize = 10
       Printer.Print "------------------------------"
    End If
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
End Sub


