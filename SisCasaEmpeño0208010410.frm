VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBUtileriasFlujoPagosMultiples 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Flujo de Caja: Pagos Múltiples"
   ClientHeight    =   9195
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12375
   Icon            =   "SisCasaEmpeño0208010410.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9195
   ScaleWidth      =   12375
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   5
      Top             =   900
      Width           =   12255
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   4440
         Picture         =   "SisCasaEmpeño0208010410.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Agregar Movimientos"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   5280
         Picture         =   "SisCasaEmpeño0208010410.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Quitar Movimiento"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox Movimiento 
         Height          =   315
         Left            =   1140
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label LMovimiento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1140
         TabIndex        =   9
         Top             =   600
         Width           =   3195
      End
      Begin VB.Label Label8 
         Caption         =   "Movimiento:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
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
      Bindings        =   "SisCasaEmpeño0208010410.frx":091E
      Height          =   6435
      Left            =   60
      TabIndex        =   3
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
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Folio"
         Caption         =   "Folio"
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
         DataField       =   "Caja"
         Caption         =   "Caja"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "NoConcepto"
         Caption         =   "NC"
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
      BeginProperty Column03 
         DataField       =   "Observacion"
         Caption         =   "Observación"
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
      BeginProperty Column04 
         DataField       =   "Importe"
         Caption         =   "Importe"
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
         DataField       =   "Pago"
         Caption         =   "Pago"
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
      BeginProperty Column06 
         DataField       =   "Resto"
         Caption         =   "Resto"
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
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   989.858
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   404.787
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   315.213
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   5969.764
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1349.858
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1335.118
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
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
            Picture         =   "SisCasaEmpeño0208010410.frx":0932
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":120C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":1526
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":1840
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":1B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":1E74
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":218E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":24A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":27C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":309C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010410.frx":34EE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label LPagos 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9960
      TabIndex        =   8
      Top             =   8700
      Width           =   2235
   End
   Begin VB.Label Label1 
      Caption         =   "Suma de Pagos Múltiples:"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7020
      TabIndex        =   7
      Top             =   8760
      Width           =   3195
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
Attribute VB_Name = "MBUtileriasFlujoPagosMultiples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFlujoPagosMultiples
'   ARCHIVO     : SisCasaEmpeño0208010410.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FLUJO DE CAJA: PAGOS MULTIPLES
'   FECHA INICIO: 15-JUN-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim FolioSiguiente As Long
Dim FolioEntrada As Long
Dim FolioSalida As Long
Dim FolioGasto As Long
Dim CLetras As String
Dim VCambio As Double
Dim VObservacion As String
Private Sub Agregar_Click()
    '----- Agregar un PAGO
    MovimientoPASO = Movimiento.Text
    FolioPASO = 0
    CajaPASO = 0
    ImporteGastoPASO = 0
    ImportePagoPASO = 0
    ObservacionPASO = ""
    NoConceptoPASO = 0
    MBCapturaPagosMultiples.Show 1
    If FolioPASO = 0 Then
       Agregar.SetFocus
       Exit Sub
    End If
    '----- Inserto Pago en BUFFER
    Sql = "INSERT INTO PagosMultiplesBUFFER(Folio, Caja, NoConcepto, Observacion, Importe, Pago, Resto) " & _
          "VALUES(" & FolioPASO & ", " & CajaPASO & ", " & NoConceptoPASO & ", '" & ObservacionPASO & "', " & ImporteGastoPASO & ", " & ImportePagoPASO & ", " & ImporteGastoPASO - ImportePagoPASO & ")"
    SBUFFER.Execute (Sql)
    '----- Refresco Grid
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosMultiplesBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Movimientos
    Movimiento.AddItem "ENTRADA"
    Movimiento.AddItem "SALIDA"
    Movimiento.ListIndex = 0
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM PagosMultiplesBUFFER")
    '----- Lleno Tabla de Captura Vacia
    Set D1 = New ADODB.Recordset
    SqlNUL = "SELECT * FROM PagosMultiplesBUFFER WHERE Folio = 0 ORDER BY Folio"
    D1.Open SqlNUL, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Calculo Totales
    CalculaTotales
    '----- Valido que haya Captura
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO Hay Folios Capturados"
       Agregar.SetFocus
       Exit Sub
    End If
    '----- Se hacen Pagos Múltiples
    If Siono("Desea hacer el Pago Múltiple ? ") = True Then
       '----- Se realiza Pago Múltiple
       Screen.MousePointer = 11
       '*****************************************
       '*                                       *
       '*     SE GENERA MOVIMIENTO MULTIPLE     *
       '*                                       *
       '*****************************************
       If Movimiento.Text = "ENTRADA" Then
          '----- Se Genera la ENTRADA
          FolioSiguiente = DameFolioEntradaCaja(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGOS MULTIPLES DE GASTOS GENERALES', " & Val(Format(LPagos.Caption, "00000000000000.00")) & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 50, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & NumeroCAJA & ", 'NO', 0)"
          SCONEXION.Execute (Sql)
       Else
          '----- Se Genera la SALIDA
          FolioSiguiente = DameFolioSalidaCaja(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEGastosSalidasCaja(NoSucursal, FolioSalida, FechaSalida, HoraSalida, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGOS MULTIPLES DE ENTRADAS A CAJA', " & Val(Format(LPagos.Caption, "0000000000000.00")) & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 51, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & NumeroCAJA & ")"
          SCONEXION.Execute (Sql)
       End If
       '*************************************************
       '*                                               *
       '*     ACTUALIZO ESTATUS DE PAGOS REALIZADOS     *
       '*                                               *
       '*************************************************
       Sql = "SELECT * FROM PagosMultiplesBUFFER ORDER BY Folio"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          While Not D1.EOF
                '----- Valido si Genero GASTO por Por PAGO PARCIAL global
                If D1!Resto <> 0 Then
                   '**************************************************
                   '*                                                *
                   '*      GENERACION AUTOMATICA DE MOVIMIENTOS      *
                   '*                                                *
                   '**************************************************
                   If Movimiento.Text = "ENTRADA" Then
                      '----- Valido Observación
                      VObservacion = IIf(Vacio(D1!Observacion) = "S", " ", D1!Observacion)
                      '----- Generación Automática de GASTO PARCIAL
                      FolioGasto = DameFolioGastoGenetal(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioGasto & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & VObservacion & "', " & D1!Resto & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', " & D1!NoConcepto & ", ' ', ' ', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & D1!Caja & ", 'NO', 0)"
                      SCONEXION.Execute (Sql)
                      '----- Generación Automática de ENTRADA PARCIAL
                      FolioEntrada = DameFolioEntradaCaja(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioEntrada & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & VObservacion & "', " & D1!Resto & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 50, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & D1!Caja & ", 'NO', 0)"
                      SCONEXION.Execute (Sql)
                      '----- Actualizo GASTO GENERAL
                      Sql = "UPDATE SICAEGastosGenerales SET Pagado = 'SI', " & _
                                                            "FolioEntrada = " & FolioSiguiente & " " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioGasto = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   Else
                      '----- Valido Observación
                      VObservacion = IIf(Vacio(D1!Observacion) = "S", " ", D1!Observacion)
                      '----- Generación Automática de SALIDA PARCIAL
                      FolioSalida = DameFolioSalidaCaja(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosSalidasCaja(NoSucursal, FolioSalida, FechaSalida, HoraSalida, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSalida & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & VObservacion & "', " & D1!Resto & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', " & D1!NoConcepto & ", ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & D1!Caja & ")"
                      SCONEXION.Execute (Sql)
                      '----- Generación Automática de ENTRADA PARCIAL
                      FolioEntrada = DameFolioEntradaCaja(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioEntrada & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & VObservacion & "', " & D1!Resto & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 50, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & D1!Caja & ", 'NO', 0)"
                      SCONEXION.Execute (Sql)
                      '----- Actualizo ENTRADA A CAJA
                      Sql = "UPDATE SICAEGastosEntradasCaja SET Pagado = 'SI', " & _
                                                               "FolioSalida = " & FolioSiguiente & " " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "FolioEntrada = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   End If
                Else
                   '***********************************************************
                   '*                                                         *
                   '*      ACTUALIZACION DE ESTATUS DE GASTOS YA PAGADOS      *
                   '*                                                         *
                   '***********************************************************
                   If Movimiento.Text = "ENTRADA" Then
                      '----- Actualizo GASTO GENERAL
                      Sql = "UPDATE SICAEGastosGenerales SET Pagado = 'SI', " & _
                                                            "FolioEntrada = " & FolioSiguiente & " " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioGasto = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   Else
                      '----- Actualizo ENTRADA A CAJA
                      Sql = "UPDATE SICAEGastosEntradasCaja SET Pagado = 'SI', " & _
                                                               "FolioSalida = " & FolioSiguiente & " " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "FolioEntrada = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   End If
                End If
                '----- Siguiente Registro
                D1.MoveNext
          Wend
       End If
       '----- Captura Denominación de BILLETE / MONEDA
       If Movimiento.Text = "ENTRADA" Then
          '****************************
          '*                          *
          '*       E N T R A D A      *
          '*                          *
          '****************************
          '----- Aceptar el Pago
          Screen.MousePointer = 0
          CantidadPASO = 0
          MBAceptarPago.LTotal.Caption = LPagos.Caption
          MBAceptarPago.Show 1
          DoEvents
          If CantidadPASO < Val(Format(LPagos.Caption, "00000000000000.00")) Then
             Mensaje "Importe Recibido MENOR al Pago Total"
             DataGrid1.SetFocus
             Exit Sub
          End If
          '----- Calculo Cambio
          VCambio = CantidadPASO - Val(Format(LPagos.Caption, "00000000000000.00"))
          '----- Pido Denominación
          CantidadImportePASO = CantidadPASO
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "ENTRADAS PAGO MULTIPLE"
          TipoPASO = "ENTRADA"
          SignoPASO = "+"
          FolioMovimientoPASO = FolioSiguiente
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(CantidadPASO, "$###,###,##0.00")
          MBCapturaDenominacion.Show 1
          '----- Regreso Cambio
          If VCambio <> 0 Then
             CantidadImportePASO = Val(Format(VCambio, "00000000000000.00"))
             CambioPASO = 0
             MensajePASO = "SI"
             NoCajaPASO = NumeroCAJA
             ProvienePASO = "CAMBIO"
             TipoPASO = "SALIDA"
             SignoPASO = "-"
             FolioMovimientoPASO = 0
             PagoPASO = 0
             MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
             MBCapturaDenominacion.LImporte.Caption = Format(VCambio, "$###,##0.00")
             MBCapturaDenominacion.Show 1
             DoEvents
          End If
          DoEvents
          '----- Imprimo la Entrada a Caja
          If ConTICKET = "SI" Then
             If Siono("Desea Imprimir el Ticket?") = True Then
                ImprimeTicketPagoMultiple FolioSiguiente, Movimiento.Text, IIf(Movimiento.Text = "ENTRADA", "PAGOS MULTIPLES DE GASTOS GENERALES", "PAGOS MULTIPLES DE ENTRADAS A CAJA")
             End If
          End If
       Else
          '**************************
          '*                        *
          '*       S A L I D A      *
          '*                        *
          '**************************
          Screen.MousePointer = 0
          CantidadImportePASO = Val(Format(LPagos.Caption, "00000000000000.00"))
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "SALIDAS DE CAJA"
          TipoPASO = "SALIDA"
          SignoPASO = "-"
          FolioMovimientoPASO = FolioSiguiente
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(LPagos.Caption, "$###,###,##0.00")
          MBCapturaDenominacion.Show 1
          DoEvents
          '----- Imprimo la Salida de Caja
          If ConTICKET = "SI" Then
             If Siono("Desea Imprimir el Ticket?") = True Then
                ImprimeTicketPagoMultiple FolioSiguiente, Movimiento.Text, IIf(Movimiento.Text = "ENTRADA", "PAGOS MULTIPLES DE GASTOS GENERALES", "PAGOS MULTIPLES DE ENTRADAS A CAJA")
             End If
          End If
       End If
    End If
    Unload Me
    Exit Sub
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Movimiento_Click()
    '----- Mensaje de Pago
    If Movimiento.Text = "ENTRADA" Then
       LMovimiento.Caption = "Pago de GASTOS"
    Else
       LMovimiento.Caption = "Pago de ENTRADAS"
    End If
End Sub
Private Sub Movimiento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Movimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Movimiento.Enabled = False
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Movimiento_LostFocus()
    Movimiento.Enabled = False
End Sub
Private Sub Quitar_Click()
    '----- Quitar Folio
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Desea Eliminar este Folio ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM PagosMultiplesBUFFER ORDER BY Folio"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
          CalculaTotales
       End If
    End If
    DataGrid1.SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CalculaTotales()
    '----- Calculo Totales de Precios
    Set D2 = New ADODB.Recordset
    Sql = "SELECT Sum(Pago) AS SumaPago FROM PagosMultiplesBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       LPagos.Caption = IIf(IsNull(D2!SumaPago), "$0.00", Format(D2!SumaPago, "$###,##0.00"))
       LPagos.Refresh
    End If
End Sub
Private Sub ImprimeTicketPagoMultiple(F As Long, T As String, Obs As String)
    '----- Cantidad en Letras
    CLetras = Left(MNLetters(Val(Format(LPagos.Caption, "0000000000000.00"))), 120)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    If T = "ENTRADA" Then
       Printer.Print " " + AjustaCentro("ENTRADA A CAJA", 20)
    Else
       Printer.Print " " + AjustaCentro("SALIDA DE CAJA", 20)
    End If
    Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("CONCEPTO DE FLUJO DE CAJA", 30)
    Printer.Print AjustaCentro(Obs, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("IMPORTE: " + Format(Val(Format(LPagos.Caption, "0000000000000.00")), "$###,##0.00"), 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(CLetras, 1, 35))
    If Val(Len(Mid(CLetras, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 36, 35))
    End If
    If Val(Len(Mid(CLetras, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 71, 35))
    End If
    If Val(Len(Mid(CLetras, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("NUMERO DE CAJA: " & NumeroCAJA, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("O B S E R V A C I O N", 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(Obs, 1, 35))
    If Val(Len(Mid(Obs, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Obs, 36, 35))
    End If
    If Val(Len(Mid(Obs, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Obs, 71, 35))
    End If
    If Val(Len(Mid(Obs, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Obs, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("A U T O R I Z O", 30)
    Printer.FontSize = 8
    Printer.Print AjustaCentro(Trim(UsuarioGLOBAL), 35)
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("RECIBIDO POR", 30)
    Printer.Print " " + AjustaCentro(UsuarioGLOBAL, 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("ENTREGADO POR", 30)
    Printer.Print " " + AjustaCentro(UsuarioGLOBAL, 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

