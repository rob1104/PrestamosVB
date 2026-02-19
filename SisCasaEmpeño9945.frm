VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBPosiblesPagosCapital 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Posibles Abonos a Capital"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4890
   Icon            =   "SisCasaEmpeño9945.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   4890
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   60
      Top             =   6540
      Width           =   2835
      _ExtentX        =   5001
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
   Begin MSDataGridLib.DataGrid DPagosPendientes 
      Bindings        =   "SisCasaEmpeño9945.frx":030A
      Height          =   5235
      Left            =   60
      TabIndex        =   0
      Top             =   540
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   9234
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
         DataField       =   "NoPagoAbono"
         Caption         =   "Pagos"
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
         DataField       =   "CapitalAbono"
         Caption         =   "Capital a Abonar"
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
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   959.811
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   2190.047
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "ESC para Cancelar selección"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   2
      Top             =   5880
      Width           =   4815
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Seleccione cuantos pagos se Abonarán al Capital"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   60
      TabIndex        =   1
      Top             =   120
      Width           =   4755
   End
End
Attribute VB_Name = "MBPosiblesPagosCapital"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBPosiblesPagosCapital
'   ARCHIVO     : SisCasaEmpeño9945.frm
'   FUNCION     : OPCIONES: BOLETAS: DETERMINO CUANTOS SE ABONA A CAPITAL EN PAGOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VPagosAbono As String
Private Sub DPagosPendientes_DblClick()
    '----- Selección de Cuantos Pagos se Abonarán a Capital
    If Datavacio(Data1.Recordset, "") = False Then
       SwESCAPE = True
       VPagosAbono = Trim(Data1.Recordset!PagosAbono)
       For I = 1 To Len(VPagosAbono) Step 2
           '----- Cambio Estatus de Abono a Capital
           Sql = "UPDATE PagosPendientesBUFFER SET Abono = 'N' WHERE NoPago = " & Val(Mid(VPagosAbono, I, 2))
           SBUFFER.Execute (Sql)
       Next I
       '----- Actualizo los Pagos a Realizar
       Sql = "INSERT INTO PagosRealizarBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
             "SELECT Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus FROM PagosPendientesBUFFER WHERE Abono = 'N'"
       SBUFFER.Execute (Sql)
       '----- Elimino el Abono a Capital de Pagos Pendientes
       Sql = "DELETE FROM PagosPendientesBUFFER WHERE Abono = 'N'"
       SBUFFER.Execute (Sql)
       Unload Me
    End If
End Sub
Private Sub DPagosPendientes_GotFocus()
    DPagosPendientes.BackColor = YELLOW
End Sub
Private Sub DPagosPendientes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       DPagosPendientes_DblClick
    End If
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub DPagosPendientes_LostFocus()
    DPagosPendientes.BackColor = WHITE
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesBUFFER WHERE Abono = 'S' ORDER BY NoPago DESC"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
End Sub
