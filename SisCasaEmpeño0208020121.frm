VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosAcumuladoClientes 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Acumulado de Clientes"
   ClientHeight    =   2790
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9945
   Icon            =   "SisCasaEmpeño0208020121.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   9945
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   9855
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   2
         Left            =   4380
         TabIndex        =   6
         Top             =   1020
         Width           =   1815
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   1320
         TabIndex        =   5
         Top             =   1020
         Width           =   1815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   4
         Top             =   660
         Width           =   8355
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2580
         Picture         =   "SisCasaEmpeño0208020121.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5340
         Picture         =   "SisCasaEmpeño0208020121.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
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
         Left            =   1320
         TabIndex        =   0
         Top             =   300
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
         Left            =   4080
         TabIndex        =   2
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "Importe Final:"
         Height          =   195
         Left            =   3240
         TabIndex        =   14
         Top             =   1080
         Width           =   1635
      End
      Begin VB.Label Label1 
         Caption         =   "Importe Inicial:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   1080
         Width           =   1635
      End
      Begin VB.Label Label4 
         Caption         =   "Cliente:"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3120
         TabIndex        =   10
         Top             =   360
         Width           =   1155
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
      Height          =   375
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   9795
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2400
      Width           =   9855
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9945
      _ExtentX        =   17542
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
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
      Top             =   3240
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
            Picture         =   "SisCasaEmpeño0208020121.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020121.frx":34DA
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
Attribute VB_Name = "MBReportesDiariosAcumuladoClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosAcumuladoClientes
'   ARCHIVO     : SisCasaEmpeño0208020121.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: ACUMULADO DE CLIENTES
'   FECHA INICIO: 20-ENE-2014
'   FECHA U.MOD.: 21-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "###########0.00")
    If Index = 2 Then Campo(2).Text = Format(Campo(2).Text, "###########0.00")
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
       If Index = 0 Then
          '----- Valído TODOS los Clientes
          If Campo(0).Text <> "TODOS" Then
             '----- Valido que exista el Cliente como NOMBRE
             Set D2 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(0).Text & "'"
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = True Then
                '----- Valido Cliente como NUMERO
                Set D3 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & Val(Campo(0).Text)
                D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D3, "") = True Then
                   '----- Valido que exista el Cliente como NOMBRE
                   Set D4 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente Like '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "'"
                   D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D4, "") = True Then
                      '----- NO Existe el Cliente
                      MensajeError "Nombre de Cliente NO Existente"
                      Campo(0).SetFocus
                      Exit Sub
                   Else
                      '----- Muestro Catálogo de Clientes
                      VarPaso11 = 0
                      VarPaso12 = ""
                      If Vacio(Campo(0).Text) = "N" Then
                         VarPaso10 = Campo(0).Text
                      End If
                      MBMuestraCatalogoClientes.Show 1
                      DoEvents
                      '----- Valido Cliente Seleccionado
                      If VarPaso11 = 0 Then
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                      '----- Actualizo Nombre de Cliente
                      Campo(0).Text = VarPaso12
                      Fecha(0).SetFocus
                      Exit Sub
                   End If
                Else
                   '----- Despliego Cliente
                   Campo(0).Text = Trim(D3!NombreCliente)
                   Fecha(0).SetFocus
                   Exit Sub
                End If
             End If
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
    If Index = 2 Then Campo(2).Text = Format(Campo(2).Text, "$###,###,##0.00")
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
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Máxima Longitud de Campos
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 15
    Campo(2).MaxLength = 15
    Campo(0).Text = "TODOS"
    Campo(1).Text = "$0.00"
    Campo(2).Text = "$0.00"
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Valido Rango de Importes
    If Val(Format(Campo(2), "00000000000000.00")) < Val(Format(Campo(1), "00000000000000.00")) Then
       MensajeError "Rango de Importes Inválido"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valído TODOS los Clientes
    If Campo(0).Text <> "TODOS" Then
       '----- Valido que exista el Cliente como NOMBRE
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(0).Text & "'"
       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = True Then
          MensajeError "Nombre de Cliente NO Existente"
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Campo(0).BackColor = WHITE
    Campo(1).BackColor = WHITE
    Campo(2).BackColor = WHITE
    SwSALIR = 1
    Screen.MousePointer = 11
    '----- Filtro Cliente
    Sql1 = ""
    If Campo(0).Text <> "TODOS" Then
       Sql1 = " NoCliente = " & DameNumeroCliente(Campo(0).Text) & " AND "
    End If
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladoClientesBUFFER")
    Set D0 = New ADODB.Recordset
    '----- Selecciono Datos
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.NoCliente, SICAEBoletas.Folio, Sum(SICAEBoletas.Prestamo + SICAEBoletas.Almacenaje) AS SumaPrestamo, SICAEBoletas.Estatus " & _
          "FROM SICAEBoletas " & _
          "WHERE (SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
          "GROUP BY SICAEBoletas.NoSucursal, SICAEBoletas.NoCliente, SICAEBoletas.Folio, SICAEBoletas.Estatus " & _
          "HAVING SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & Sql1 & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                "(Sum(SICAEBoletas.Prestamo + SICAEBoletas.Almacenaje) >= " & Val(Format(Campo(1), "00000000000000.00")) & " AND " & _
                 "Sum(SICAEBoletas.Prestamo + SICAEBoletas.Almacenaje) <= " & Val(Format(Campo(2), "00000000000000.00")) & ") " & _
          "ORDER BY SICAEBoletas.NoCliente, SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ACUMULADO DE CLIENTES     ", Avance, Contador / Registros, True
             '----- Inserto Datos en BUFFER
             Sql = "INSERT INTO ReporteAcumuladoClientesBUFFER(NoCliente, NombreCliente, Folio, Prestamo, Estatus) " & _
                   "VALUES(" & D0!NoCliente & ", '" & DameNombreCliente(D0!NoCliente) & "', " & D0!Folio & ", " & D0!SumaPrestamo & ", '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteAcumuladoClientesBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Acumulado de Clientes
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 10
       VCRReporte = "Sicae0208020121.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "ACUMULADO DE CLIENTES"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Rango": CRParametros(8) = "RANGO DE FECHAS: DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "Cliente": CRParametros(9) = "CLIENTE: " & Trim(Campo(0).Text)
       TCRParametros(10) = "RangoImporte": CRParametros(10) = "RANGO DE IMPORTES: DE " + Format(Campo(1), "$##,###,##0.00") + " A " + Format(Campo(2), "$##,###,##0.00")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: ACUMULADO DE CLIENTES"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Campo(0).Enabled = True
    Campo(1).Enabled = True
    Campo(2).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
