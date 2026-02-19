VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCatalogosDiasFestivos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Días Festivos"
   ClientHeight    =   7890
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7635
   Icon            =   "SisCasaEmpeño02080302.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   7635
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Mes 
      Height          =   315
      Left            =   1560
      TabIndex        =   2
      Top             =   7440
      Width           =   2535
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   540
      TabIndex        =   1
      Top             =   7440
      Width           =   435
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   8040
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
      Bindings        =   "SisCasaEmpeño02080302.frx":030A
      Height          =   6315
      Left            =   60
      TabIndex        =   0
      Top             =   960
      Width           =   5835
      _ExtentX        =   10292
      _ExtentY        =   11139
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
         DataField       =   "Dia"
         Caption         =   "Día"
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
         DataField       =   "DescripcionMes"
         Caption         =   "Mes"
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
            ColumnWidth     =   659.906
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   4589.858
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   7635
      _ExtentX        =   13467
      _ExtentY        =   1588
      ButtonWidth     =   2593
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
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
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   7980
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
            Picture         =   "SisCasaEmpeño02080302.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":2DA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080302.frx":31F4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Caption         =   "Mes:"
      Height          =   195
      Left            =   1140
      TabIndex        =   6
      Top             =   7500
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "Día:"
      Height          =   195
      Left            =   60
      TabIndex        =   5
      Top             =   7500
      Width           =   675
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
      Left            =   6000
      TabIndex        =   4
      Top             =   1020
      Width           =   1515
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
Attribute VB_Name = "MBCatalogosDiasFestivos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosDiasFestivos
'   ARCHIVO     : SisCasaEmpeño02080302.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: DIAS FESTIVOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind01 As Integer
Dim KeyFind02 As Integer
Dim SwBuscar As Integer
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!Dia), 0, Data1.Recordset!Dia)
       Mes.ListIndex = IIf(IsNull(Data1.Recordset!Mes), 0, Data1.Recordset!Mes - 1)
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Campo(0).Enabled = False
    Mes.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Campo(0).Enabled = True
    Mes.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    Campo(0).Text = ""
    Mes.ListIndex = 0
End Sub
Private Sub Inicio()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = True
    Toolbar1.Buttons(2).Visible = True
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = True
    Mnu_Opciones_Alta.Visible = True
    Mnu_Opciones_Baja.Visible = True
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
End Sub
Private Sub CambiaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = True
    Toolbar1.Buttons(4).Visible = True
    Toolbar1.Buttons(5).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Baja.Visible = False
    Mnu_Opciones_Confirmar.Visible = True
    Mnu_Opciones_Cancelar.Visible = True
    Mnu_Opciones_Salir.Visible = True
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
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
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
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    SwGraba = 0
    SwBuscar = 0
    Estatus.Caption = ""
    '----- Defino Meses
    Mes.AddItem "01: " + Meses(1)
    Mes.AddItem "02: " + Meses(2)
    Mes.AddItem "03: " + Meses(3)
    Mes.AddItem "04: " + Meses(4)
    Mes.AddItem "05: " + Meses(5)
    Mes.AddItem "06: " + Meses(6)
    Mes.AddItem "07: " + Meses(7)
    Mes.AddItem "08: " + Meses(8)
    Mes.AddItem "09: " + Meses(9)
    Mes.AddItem "10: " + Meses(10)
    Mes.AddItem "11: " + Meses(11)
    Mes.AddItem "12: " + Meses(12)
    '----- Inicializo Valores
    Inicializa
    '----- Lleno Tabla de Días Festivos
    CargaDiasFestivos
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM CatalogoDiasFestivosBUFFER ORDER BY Mes, Dia"
    D1.Open SqlNUM, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 2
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
Private Sub Mes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Mes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido que no exista el Día Festivo
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoDiasFestivos WHERE Dia = " & Val(Campo(0).Text) & " AND " & _
                                                           "Mes = " & Val(Left(Mes.Text, 2))
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          MensajeError "Día Festivo YA Existe"
          Campo(0).Text = ""
          Campo(0).SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Mnu_Opciones_Alta_Click()
    '----- Alta de Días Festivos
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Días Festivos
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay DIAS FESTIVOS dados de Alta"
       Exit Sub
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    KeyFind01 = Val(Campo(0).Text)
    KeyFind02 = Val(Left(Mes.Text, 2))
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = NARANJA
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    If Siono("Desea Continuar con la BAJA ? ") = True Then
       '----- Se realiza Baja Física
       Sql = "DELETE FROM SICAECatalogoDiasFestivos WHERE Dia = " & Val(Campo(0).Text) & " AND Mes = " & Val(Left(Mes.Text, 2))
       SCONEXION.Execute (Sql)
       SwGraba = 0
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Dia = " & KeyFind01
       Data1.Recordset.Find "Mes = " & KeyFind02
    End If
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Dia = " & KeyFind01
       Data1.Recordset.Find "Mes = " & KeyFind02
    End If
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Ejecuta Alta
    Select Case SwGraba
           Case Is = 1
                '----- Valido que no exista el Día Festivo
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoDiasFestivos WHERE Dia = " & Val(Campo(0).Text) & " AND " & _
                                                                    "Mes = " & Val(Left(Mes.Text, 2))
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "Día Festivo YA Existe"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   KeyFind01 = Val(Campo(0).Text)
                   KeyFind02 = Val(Left(Mes.Text, 2))
                   Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM)" & _
                         "VALUES(" & Val(Campo(0).Text) & ", " & Val(Left(Mes.Text, 2)) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Dia = " & KeyFind01
       Data1.Recordset.Find "Mes = " & KeyFind02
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
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Alta
                Mnu_Opciones_Alta_Click
           Case Is = 2  '----- Baja
                Mnu_Opciones_Baja_Click
           Case Is = 3  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 4  '----- Cancelar
                Mnu_Opciones_Cancelar_Click
           Case Is = 5 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Refresca()
    '----- Refresca el Data Recordset del Catálogo
    CargaDiasFestivos
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUM, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CargaDiasFestivos()
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM CatalogoDiasFestivosBUFFER")
    '----- Se Cargan Días Festivos
    Screen.MousePointer = 11
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoDiasFestivos ORDER BY Mes, Dia"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       While Not D2.EOF
             '----- Inserto Buffer
             Sql = "INSERT INTO CatalogoDiasFestivosBUFFER(Dia, Mes, DescripcionMes) " & _
                   "VALUES(" & D2!Dia & ", " & D2!Mes & ", '" & Meses(D2!Mes) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Sub

