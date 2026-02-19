VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MEDespliegaRevaluacionesPrecios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Revaluaciones de Precios"
   ClientHeight    =   6975
   ClientLeft      =   2580
   ClientTop       =   885
   ClientWidth     =   5445
   Icon            =   "SisCasaEmpeño9937.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   5445
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   615
      Left            =   2040
      TabIndex        =   4
      Top             =   6300
      Width           =   1815
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   0
      Top             =   60
      Width           =   555
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   615
      Left            =   120
      TabIndex        =   2
      Top             =   6300
      Width           =   1875
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   360
      Top             =   9060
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
      Bindings        =   "SisCasaEmpeño9937.frx":030A
      Height          =   5715
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   5235
      _ExtentX        =   9234
      _ExtentY        =   10081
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
         DataField       =   "NoRevaluacion"
         Caption         =   "Folio"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "DFechaRevaluacion"
         Caption         =   "Fecha de Revaluación"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MMM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   3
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
            ColumnWidth     =   1319.811
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1785.26
         EndProperty
      EndProperty
   End
   Begin VB.Label Label4 
      Caption         =   "Año de Revaluación:"
      Height          =   195
      Left            =   180
      TabIndex        =   3
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "MEDespliegaRevaluacionesPrecios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEDespliegaRevaluacionesPrecios
'   ARCHIVO     : SisCasaEmpeño9937.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: DESPLIEGA LOS FOLIOS DE REVALUACION DE PRECIOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    If Datavacio(Data1.Recordset, "") = False Then
       FechaPASO = Mid(Data1.Recordset!DFechaRevaluacion, 1, 2) + "/" + Mid(Data1.Recordset!DFechaRevaluacion, 4, 2) + "/" + Mid(Data1.Recordset!DFechaRevaluacion, 7, 4)
    Else
       FechaPASO = ""
    End If
    Unload Me
End Sub
Private Sub Campo_Change(Index As Integer)
    '----- Cargo Folios de Revaluación de Precios
    CargaFoliosRevaluacion Val(Campo(0).Text)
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
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    FechaPASO = ""
    Unload Me
End Sub
Private Sub DataGrid1_DblClick()
    If Datavacio(Data1.Recordset, "") = False Then
       Aceptar_Click
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If Datavacio(Data1.Recordset, "") = False Then
       If KeyAscii = 13 Then
          Aceptar_Click
       End If
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino el Año
    Campo(0).Text = Format(FechaSISTEMA, "yyyy")
    '----- Longitud de Captura
    Campo(0).MaxLength = 4
    '----- Cargo Folios de Revaluación
    CargaFoliosRevaluacion Val(Campo(0).Text)
End Sub
Private Sub CargaFoliosRevaluacion(A As Integer)
    '----- Cargo Folios de Adjudicación
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT Mid(FechaRevaluacion, 7, 2) + '-' + Mid(FechaRevaluacion, 5, 2) + '-' + Mid(FechaRevaluacion, 1, 4) AS DFechaRevaluacion, " & _
             "FechaRevaluacion, NoRevaluacion, Anio FROM SICAERevaluacionPrecios " & _
             "GROUP BY FechaRevaluacion, NoRevaluacion, Anio " & _
             "HAVING Anio = " & Val(Campo(0).Text) & " ORDER BY FechaRevaluacion"
    Else
       Sql = "SELECT SubString(FechaRevaluacion, 7, 2) + '-' + SubString(FechaRevaluacion, 5, 2) + '-' + SubString(FechaRevaluacion, 1, 4) AS DFechaRevaluacion, " & _
             "FechaRevaluacion, NoRevaluacion, Anio FROM SICAERevaluacionPrecios " & _
             "GROUP BY FechaRevaluacion, NoRevaluacion, Anio " & _
             "HAVING Anio = " & Val(Campo(0).Text) & " ORDER BY FechaRevaluacion"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
