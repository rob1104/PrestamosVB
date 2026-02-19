VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBDespliegaPrevioPagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Previo de Pagos"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8850
   Icon            =   "SisCasaEmpeño9944.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   8850
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   60
      Top             =   7800
      Width           =   1995
      _ExtentX        =   3519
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
   Begin VB.Frame Datos 
      Height          =   7335
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   8835
      Begin VB.TextBox TRecargo 
         Height          =   315
         Left            =   2820
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.TextBox TSucursal 
         Height          =   315
         Left            =   2340
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   1035
         Left            =   180
         Picture         =   "SisCasaEmpeño9944.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Aceptar"
         Top             =   6180
         Width           =   1275
      End
      Begin MSDataGridLib.DataGrid Pagos 
         Bindings        =   "SisCasaEmpeño9944.frx":074C
         Height          =   4995
         Left            =   180
         TabIndex        =   0
         Top             =   1080
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   8811
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "NoPago"
            Caption         =   "No."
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
         BeginProperty Column01 
            DataField       =   "Estatus"
            Caption         =   "Estatus"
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
            DataField       =   "DFechaVencimiento"
            Caption         =   "Fecha Vence"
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
            DataField       =   "Capital"
            Caption         =   "Capital"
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
         BeginProperty Column04 
            DataField       =   "Interes"
            Caption         =   "Comisión"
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
            DataField       =   "Importe"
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
            DataField       =   "DiasVencidos"
            Caption         =   "D.V."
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
         BeginProperty Column07 
            DataField       =   "Recargos"
            Caption         =   "Recargos"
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
            AllowSizing     =   0   'False
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               DividerStyle    =   5
               Locked          =   -1  'True
               ColumnWidth     =   629.858
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   824.882
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1275.024
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1214.929
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1230.236
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1214.929
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   645.165
            EndProperty
            BeginProperty Column07 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   945.071
            EndProperty
         EndProperty
      End
      Begin VB.Label TotalTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   6720
         TabIndex        =   13
         Top             =   6900
         Width           =   1995
      End
      Begin VB.Label TotalPagos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   6720
         TabIndex        =   11
         Top             =   6180
         Width           =   1995
      End
      Begin VB.Label TotalRecargos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   6720
         TabIndex        =   9
         Top             =   6540
         Width           =   1995
      End
      Begin VB.Label LFolio 
         Alignment       =   1  'Right Justify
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
         Left            =   840
         TabIndex        =   5
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label LCliente 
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
         Left            =   840
         TabIndex        =   3
         Top             =   600
         Width           =   5475
      End
      Begin VB.Label Label9 
         Caption         =   "Folio:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   4
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Total de Pagos:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4980
         TabIndex        =   10
         Top             =   6240
         Width           =   1995
      End
      Begin VB.Label Label3 
         Caption         =   "Total de Recargos:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4980
         TabIndex        =   12
         Top             =   6600
         Width           =   1995
      End
      Begin VB.Label Label5 
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4980
         TabIndex        =   14
         Top             =   6960
         Width           =   1995
      End
   End
End
Attribute VB_Name = "MBDespliegaPrevioPagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBDespliegaPrevioPagos
'   ARCHIVO     : SisCasaEmpeño9944.frm
'   FUNCION     : OPCIONES: BOLETAS: DESPLIEGA LOS PAGOS PENDIENTES ANTES DE REALIZAR UN PAGO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasVencidos As Integer
Dim VRecargos As Double
Dim VRecargosCorridos As Double
Private Sub Aceptar_Click()
     Unload Me
End Sub
Private Sub Form_Activate()
    Screen.MousePointer = 11
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM PagosPendientesPrevioBUFFER")
    '----- Cargo Pagos Pendientes
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & Val(TSucursal.Text) & " AND " & _
                                              "Folio = " & LFolio.Caption & " " & _
                                              "ORDER BY NoPago"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       D0.MoveFirst
       While Not D0.EOF
             '----- Calculo Días Vencidos
             VDiasVencidos = DameDiasVencidos(CDate(Format(FechaPREVIO, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
             '----- Calculo Recargos Normales
             VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
             '----- Calculo Recargos Interes Corrido
             VRecargosCorridos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
             '----- Inserto Pagos en Buffer
             Sql = "INSERT INTO PagosPendientesPrevioBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                   "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & IIf(D0!Estatus = "PE", VDiasVencidos, 0) & ", " & IIf(D0!Estatus = "PE", VRecargos, 0) & ", " & IIf(D0!Estatus = "PE", VRecargosCorridos, 0) & ", " & _
                   D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", '*', 0, '*', 0, '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '----- Refresco el Grid
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesPrevioBUFFER ORDER BY NoPago"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Calculo Recargos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Recargos) AS SRecargos, Sum(Importe) AS SImporte FROM PagosPendientesPrevioBUFFER WHERE DiasVencidos <> 0"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       TotalPagos.Caption = IIf(IsNull(D1!SImporte), "$0.00", Format(D1!SImporte, "$##,###,##0.00"))
       TotalRecargos.Caption = IIf(IsNull(D1!SRecargos), "$0.00", Format(D1!SRecargos, "$##,###,##0.00"))
       TotalTotal.Caption = Format(Val(StripString(TotalPagos.Caption)) + Val(StripString(TotalRecargos.Caption)), "$##,###,##0.00")
    End If
    If Val(StripString(TotalTotal.Caption)) = 0 Then
       '----- Calculo Pagos sin Recargos
       Set D2 = New ADODB.Recordset
       Sql = "SELECT TOP 1 * FROM PagosPendientesPrevioBUFFER WHERE Estatus = 'PE' ORDER BY NoPago"
       D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = False Then
          TotalPagos.Caption = IIf(IsNull(D2!Importe), "$0.00", Format(D2!Importe, "$##,###,##0.00"))
          TotalTotal.Caption = Format(Val(StripString(TotalPagos.Caption)) + Val(StripString(TotalRecargos.Caption)), "$##,###,##0.00")
       Else
          TotalPagos.Caption = "$0.00"
          TotalRecargos.Caption = "$0.00"
          TotalTotal.Caption = "$0.00"
       End If
    End If
    Datos.Visible = True
    Screen.MousePointer = 0
End Sub
Private Sub Pagos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Unload Me
       Exit Sub
    End If
    If KeyCode = KEY_RETURN Then
       Aceptar.SetFocus
    End If
End Sub

