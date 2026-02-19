VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesOperativosConsumoProducto 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Consumo por Producto"
   ClientHeight    =   3690
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8910
   Icon            =   "SisCasaEmpeño0210060209.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   8910
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   2235
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   6
         Top             =   1320
         Width           =   1815
      End
      Begin VB.CommandButton CatProductos 
         Height          =   315
         Left            =   3420
         Picture         =   "SisCasaEmpeño0210060209.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         ToolTipText     =   "Despliega Catálogo de Productos"
         Top             =   1320
         Width           =   315
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   5
         Top             =   960
         Width           =   7155
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   4
         Top             =   600
         Width           =   7155
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño0210060209.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2760
         Picture         =   "SisCasaEmpeño0210060209.frx":091E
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
         Index           =   1
         Left            =   4020
         TabIndex        =   2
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
      Begin VB.Label Label4 
         Caption         =   "No. Código:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   1380
         Width           =   1755
      End
      Begin VB.Label NombreCodigo 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H000080FF&
         Height          =   795
         Left            =   3840
         TabIndex        =   15
         Top             =   1320
         Width           =   4815
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label1 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label5 
         Caption         =   "A Fecha:"
         Height          =   195
         Index           =   1
         Left            =   3240
         TabIndex        =   12
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   300
         Width           =   1455
      End
   End
   Begin VB.PictureBox Avance 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   60
      ScaleHeight     =   255
      ScaleWidth      =   8715
      TabIndex        =   9
      Top             =   3240
      Width           =   8775
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8910
      _ExtentX        =   15716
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
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   3840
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
            Picture         =   "SisCasaEmpeño0210060209.frx":0C28
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":1502
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":181C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":1B36
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":1E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":216A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":2484
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":279E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":2AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":3392
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060209.frx":37E4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MEReportesOperativosConsumoProducto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesOperativosConsumoProducto
'   ARCHIVO     : SisCasaEmpeño0210060209.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: CONSUMO POR PRODUCTO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VReal As Double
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
    If KeyCode = KEY_F4 And Index = 0 Then
       KeyCode = 0
       CatProductos_Click
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido Campo NO vacio
          If Vacio(Campo(0).Text) = "S" Then Exit Sub
          '----- Valido longitud de Código
          If Len(Trim(Campo(0).Text)) <> 10 Then
             MensajeError "Longitud del Código de Producto Inválida"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que exista el Código de Producto
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                           "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                           "NoCodigo = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "Código de Producto NO existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          Else
             NombreCodigo.Caption = IIf(IsNull(D1!Descripcion), "", Trim(D1!Descripcion))
             NombreCodigo.Refresh
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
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
Private Sub CatProductos_Click()
    '----- Catalogo de Productos
    VarPaso11 = ""
    VarPaso12 = ""
    SqlCargaNUME = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                            "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " " & _
                                                            "ORDER BY NoCodigo"
    SqlCargaALFA = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                            "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " " & _
                                                            "ORDER BY Descripcion"
    MEMuestraCatalogoProductos.LFecha.Visible = False
    MEMuestraCatalogoProductos.Fecha(0).Visible = False
    MEMuestraCatalogoProductos.CatFechas(0).Visible = False
    MEMuestraCatalogoProductos.Show 1
    DoEvents
    '----- Valido Producto
    If VarPaso11 = "" Then
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que el Código de Producto NO este en el Buffer de Captura
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                     "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                     "NoCodigo = " & Val(VarPaso11)
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = True Then
       MensajeError "Código de Producto NO existente"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Actualizo Valores
    Campo(0).Text = VarPaso11
    Campo(0).SelStart = Len(Campo(0).Text)
    Campo(0).SetFocus
    NombreCodigo.Caption = VarPaso12
    Fecha(0).SetFocus
End Sub
Private Sub Datos_Click(Index As Integer)
    If Index = 0 Then
       CargoSubClasificaciones
       Campo(0).Text = ""
       NombreCodigo.Caption = ""
    End If
    If Index = 1 Then
       Campo(0).Text = ""
       NombreCodigo.Caption = ""
    End If
End Sub
Private Sub Datos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Datos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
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
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
    Fecha(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 11
    '----- Inicializo Fecha
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Campo(0).MaxLength = 10
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido que haya Producto
    If Vacio(Campo(0).Text) = "S" Then
       MensajeError "Código de Producto Inválido !!!!"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Rango de Fechas
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fecha Inválido !!!!"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Frame1.Enabled = False
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    Campo(0).Enabled = False
    Datos(0).Enabled = False
    Datos(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    NombreCodigo.Enabled = False
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Campo(0).BackColor = WHITE
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ConsumoDetalleBUFFER")
    Sql1 = "": Sql2 = ""
    '----- Checo Clasificación
    Sql1 = " AND SICAEMovimientosInventarioDetalle.NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " "
    '----- Checo Sub Clasificación
    Sql2 = " AND SICAEMovimientosInventarioDetalle.NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " "
    '----- Selecciono Datos de Ordenes de Entrada y Salida
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosInventarioGeneral.NoMovimiento, SICAEMovimientosInventarioGeneral.TipoMovimiento, SICAEMovimientosInventarioGeneral.FechaMovimiento, SICAEMovimientosInventarioDetalle.NoClasificacion, SICAEMovimientosInventarioDetalle.NoSubClasificacion, SICAEMovimientosInventarioDetalle.NoCodigo, SICAEMovimientosInventarioDetalle.Cantidad, SICAEMovimientosInventarioGeneral.QuienRecibe, SICAEMovimientosInventarioGeneral.QuienEntrega " & _
          "FROM SICAEMovimientosInventarioGeneral " & _
          "INNER JOIN SICAEMovimientosInventarioDetalle ON (SICAEMovimientosInventarioGeneral.TipoMovimiento = SICAEMovimientosInventarioDetalle.TipoMovimiento) AND " & _
                                                          "(SICAEMovimientosInventarioGeneral.NoMovimiento = SICAEMovimientosInventarioDetalle.NoMovimiento) " & _
          "WHERE (SICAEMovimientosInventarioGeneral.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosInventarioGeneral.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEMovimientosInventarioDetalle.NoCodigo = " & Val(Campo(0).Text) & " AND " & _
                 "SICAEMovimientosInventarioGeneral.Estatus = 'A' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Avance.Cls
       Contador = 0: VReal = 0
       For I = 1 To Registros
           '----- Despliego Línea de Avance
           Contador = Contador + 1
           UpdateStatus NARANJA, "CONSUMO POR PRODUCTO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Calculo Inventario Real del Producto
           Select Case D1!TipoMovimiento
                  Case Is = "E"
                       VReal = VReal + D1!Cantidad
                  Case Is = "S"
                       VReal = VReal - D1!Cantidad
                  Case Is = "D"
                       VReal = VReal + D1!Cantidad
           End Select
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO ConsumoDetalleBUFFER(NoMovimiento, TipoMovimiento, NoClasificacion, NombreEmpresa, NoSubClasificacion, NombreSucursal, NoCodigo, Descripcion, Cantidad, QuienRecibe, QuienEntrega, FechaMovimiento) " & _
                 "VALUES(" & D1!NoMovimiento & ", '" & D1!TipoMovimiento & "', " & Val(Left(Datos(0).Text, 3)) & ", '" & Trim(Mid(Datos(0).Text, 6, 60)) & "', " & Val(Left(Datos(1).Text, 3)) & ", '" & Trim(Mid(Datos(1).Text, 6, 60)) & "', " & _
                 D1!NoCodigo & ", '" & DameDescripcionProducto(D1!NoCodigo, D1!NoClasificacion, D1!NoSubClasificacion) & "', " & D1!Cantidad & ", '" & IIf(Vacio(D1!QuienRecibe) = "S", "N O   C A P T U R A", D1!QuienRecibe) & "', '" & IIf(Vacio(D1!QuienEntrega) = "S", "N O   C A P T U R A", D1!QuienEntrega) & "', '" & _
                 Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd/mmm/yyyy") & "')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ConsumoDetalleBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Frame1.Enabled = True
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       Campo(0).Enabled = True
       Datos(0).Enabled = True
       Datos(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       NombreCodigo.Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Impresión del Consumo por Producto
    SCRParametro = "": SCROrden = 0
    VCRParametros = 9
    VCRReporte = "Sicae0210060209.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "CONSUMO POR PORDUCTO"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " & Format(Format(Fecha(0).Text, "dd/mmm/yyyy"), ">") & " AL " & Format(Format(Fecha(1).Text, "dd/mmm/yyyy"), ">")
    TCRParametros(9) = "Inventario": CRParametros(9) = Format(VReal, "#,###,##0.00")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: CONSUMO POR PRODUCTO"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    Campo(0).Enabled = True
    Datos(0).Enabled = True
    Datos(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    NombreCodigo.Enabled = True
    Frame1.Enabled = True
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Orden_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CargoClasificaciones()
    Datos(0).Clear
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY NoClasificacion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    Datos(1).Clear
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " " & _
                                                        "ORDER BY NoSubClasificacion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(1).AddItem Format(D0!NoSubClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(1).ListIndex = 0
    End If
End Sub


