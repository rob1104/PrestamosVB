VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAuditoriaPrestamosMayores 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Préstamos Mayores"
   ClientHeight    =   3105
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10650
   Icon            =   "SisCasaEmpeño0208020303.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   10650
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Datos 
      Height          =   1815
      Left            =   60
      TabIndex        =   12
      Top             =   900
      Width           =   10575
      Begin VB.ComboBox Orden 
         Height          =   315
         Left            =   1080
         TabIndex        =   8
         Top             =   1320
         Width           =   1755
      End
      Begin VB.ComboBox Orden2 
         Height          =   315
         Left            =   2880
         TabIndex        =   9
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox Agrupado 
         Height          =   315
         Left            =   6360
         TabIndex        =   7
         Top             =   960
         Width           =   1755
      End
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   1080
         TabIndex        =   6
         Top             =   960
         Width           =   4335
      End
      Begin VB.ComboBox Boletas 
         Height          =   315
         Left            =   1080
         TabIndex        =   5
         Top             =   600
         Width           =   9375
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   4980
         Picture         =   "SisCasaEmpeño0208020303.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   7440
         Picture         =   "SisCasaEmpeño0208020303.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   0
         Top             =   240
         Width           =   1635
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
         Left            =   3720
         TabIndex        =   1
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
         Left            =   6180
         TabIndex        =   3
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
      Begin VB.Label Label8 
         Caption         =   "Orden:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1380
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "Agrupado:"
         Height          =   195
         Left            =   5520
         TabIndex        =   18
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label Label6 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   1020
         Width           =   1515
      End
      Begin VB.Label Label4 
         Caption         =   "Boletas:"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   660
         Width           =   1515
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Left            =   2880
         TabIndex        =   15
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "A Fecha:"
         Height          =   195
         Left            =   5460
         TabIndex        =   14
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Cantidad:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   300
         Width           =   1395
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
      ScaleWidth      =   10515
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   2760
      Width           =   10575
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   10650
      _ExtentX        =   18785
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
            Caption         =   "          F9 Salir           "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   3360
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
            Picture         =   "SisCasaEmpeño0208020303.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020303.frx":34DA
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
Attribute VB_Name = "MBReportesAuditoriaPrestamosMayores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaPrestamosMayores
'   ARCHIVO     : SisCasaEmpeño0208020303.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: PRESTAMOS MAYORES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 02-OCT-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCapital As Double
Private Sub Agrupado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Agrupado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Boletas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Boletas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Categoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Categoria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
    Fecha(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Inicializo Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Campo(0).MaxLength = 60
    '----- Cargo Tipo de Agrupación del Reporte
    Agrupado.AddItem "POR BOLETA"
    Agrupado.AddItem "POR CLIENTE"
    Agrupado.ListIndex = 0
    '----- Cargo Orden
    Orden.AddItem "CANTIDAD"
    Orden.AddItem "BOLETA"
    Orden.AddItem "CLIENTE"
    Orden.ListIndex = 0
    Orden2.AddItem "ASCENDENTE"
    Orden2.AddItem "DESCENDENTE"
    Orden2.ListIndex = 0
    '----- Cargo Estatus Boletas
    CargoEstatusBoletas
    '----- Cargo Categorias
    CargaCategorias
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe de Préstamo
    If Val(Campo(0).Text) = 0 Then
       MensajeError "Importe de Préstamo Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Campo(0).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Boletas.Enabled = False
    Categoria.Enabled = False
    Agrupado.Enabled = False
    Orden.Enabled = False
    Orden2.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    DoEvents
    Campo(0).BackColor = WHITE
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    '----- Inicializo Valores
    Sql1 = "": Sql2 = "": Sql3 = ""
    Screen.MousePointer = 11
    '----- Determino Filtros
    Sql1 = ""
    If Boletas.Text = "VIGENTES" Then
       Sql1 = " AND Estatus = 'PE' "
    End If
    If Boletas.Text = "REFRENDADAS" Then
       Sql1 = " AND Estatus = 'RE' "
    End If
    If Boletas.Text = "LIQUIDADAS" Then
       Sql1 = " AND Estatus = 'LI' "
    End If
    If Boletas.Text = "ABONO A CAPITAL" Then
       Sql1 = " AND Estatus = 'AC' "
    End If
    If Boletas.Text = "CAMBIATE A PAGOS" Then
       Sql1 = " AND Estatus = 'CF' "
    End If
    If Boletas.Text = "ADJUDICADAS" Then
       Sql1 = " AND Estatus = 'EN' "
    End If
    If Boletas.Text = "CANCELADAS" Then
       Sql1 = " AND Estatus = 'CA' "
    End If
    If Boletas.Text = "LIQUIDADAS NORMALMENTE" Then
       Sql1 = " AND Estatus = 'FI' "
    End If
    If Boletas.Text = "LIQUIDADAS POR REESTRUCTURA PRESTAMO" Then
       Sql1 = " AND Estatus = 'FR' "
    End If
    If Boletas.Text = "LIQUIDADAS TOTALMENTE" Then
       Sql1 = " AND Estatus = 'FA' "
    End If
    If Boletas.Text = "LIQUIDADAS POR CAMBIO A TRADICIONAL" Then
       Sql1 = " AND Estatus = 'FC' "
    End If
    If Boletas.Text = "CANCELADAS POR ASIGNACION DE NUEVO FOLIO" Then
       Sql1 = " AND Estatus = 'CN' "
    End If
    If Boletas.Text = "CANCELADAS POR INCREMENTO DE FOLIO" Then
       Sql1 = " AND Estatus = 'CI' "
    End If
    If Boletas.Text = "CANCELADAS VIRTUALMENTE" Then
       Sql1 = " AND Estatus = 'CV' "
    End If
    If Boletas.Text = "TODAS" Then
       Sql1 = " AND Estatus IN ('RE','LI','AC','CF','PE','FI','FR','FA','FC','EN','CA','CN','CI','CV') "
    End If
    '----- Determino Categoría
    If Categoria.Text <> "TODAS LAS CATEGORIAS" Then
       Sql3 = " AND NoCategoria = " & Val(Left(Categoria.Text, 2)) & " "
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReportePrestamosMayoresBUFFER")
    '*********************************************
    '*                                           *
    '*     Selecciono Datos de Boletas PAGOS     *
    '*                                           *
    '*********************************************
    Set D1 = New ADODB.Recordset
    If Agrupado.Text = "POR BOLETA" Then
       Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente " & _
             "FROM SICAEBoletas " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEBoletas.TipoPrestamo IN ('TR','PF') AND " & _
                   "SICAEBoletas.Prestamo + SICAEBoletas.Interes >= " & Val(Campo(0).Text) & " AND " & _
                  "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql3
    Else
       Sql = "SELECT SICAECatalogoClientes.NombreCliente, SICAEBoletas.NoCategoria, Sum(SICAEBoletas.Prestamo) AS SumaCapital, Sum(SICAEBoletas.Interes) AS SumaComision, SICAEBoletas.Estatus " & _
             "FROM SICAEBoletas " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEBoletas.TipoPrestamo IN ('TR','PF') AND " & _
                  "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
             "GROUP BY SICAECatalogoClientes.NombreCliente, SICAEBoletas.NoCategoria, SICAEBoletas.Estatus HAVING Sum(SICAEBoletas.Prestamo) + Sum(SICAEBoletas.Interes) >= " & Val(Campo(0).Text) & Sql1 & Sql3
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Avance.Visible = True
       Avance.Cls
       Contador = 0
       For I = 1 To Registros
           '----- Despliego Línea de Avance
           Contador = Contador + 1
           UpdateStatus NARANJA, "PRESTAMOS MAYORES  " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Grabo Buffer de Impresión
           If Agrupado.Text = "POR BOLETA" Then
              '----- Obtengo Pagos Hechos
              CapitalPASO = 0: InteresPASO = 0
              VCapital = DamePagoCompleto(D1!NoSucursal, D1!Folio)
              '----- Inserto Datos en Buffer de Impresión
              Sql = "INSERT INTO ReportePrestamosMayoresBUFFER(Folio, TipoPrestamo, Cliente, FechaBoleta, Usuario, Estatus, Capital, Comision, Total, NoCategoria, Categoria, CapitalRecuperado, ComisionRecuperada) " & _
                    "VALUES(" & D1!Folio & ", '" & D1!TipoPrestamo & "', '" & D1!NombreCliente & "', '" & Format(Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"), ">") & "', '" & DameUsuario(D1!NoUsuario) & "', '" & D1!Estatus & "', " & D1!Prestamo & ", " & D1!Interes & ", " & D1!Prestamo + D1!Interes & ", " & D1!NoCategoria & ", '" & DameNombreCategoria(D1!NoCategoria) & "', " & VCapital & ", " & InteresPASO & ")"
              SBUFFER.Execute (Sql)
           Else
              Sql = "INSERT INTO ReportePrestamosMayoresBUFFER(Cliente, Estatus, Capital, Comision, Total, NoCategoria, Categoria) " & _
                    "VALUES('" & D1!NombreCliente & "', '" & D1!Estatus & "', " & D1!SumaCapital & ", " & D1!SumaComision & ", " & D1!SumaCapital + D1!SumaComision & ", " & D1!NoCategoria & ", '" & DameNombreCategoria(D1!NoCategoria) & "')"
              SBUFFER.Execute (Sql)
           End If
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    Screen.MousePointer = 0
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReportePrestamosMayoresBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Campo(0).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Boletas.Enabled = True
       Categoria.Enabled = True
       Agrupado.Enabled = True
       Orden.Enabled = True
       Orden2.Enabled = True
       Campo(0).SetFocus
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Préstamos Mayores
    Select Case Trim(Orden.Text)
           Case Is = "CANTIDAD"
                SCRParametro = "Total"
           Case Is = "BOLETA"
                SCRParametro = "Folio"
           Case Is = "CLIENTE"
                SCRParametro = "Cliente"
    End Select
    If Trim(Orden2.Text) = "ASCENDENTE" Then
       SCROrden = 0
    Else
       SCROrden = 1
    End If
    VCRParametros = 14
    If Agrupado.Text = "POR BOLETA" Then
       VCRReporte = "Sicae0208020303-01.RPT"
    Else
       VCRReporte = "Sicae0208020303-02.RPT"
    End If
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "PRESTAMOS MAYORES"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "FechaInicial": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "FechaFinal": CRParametros(9) = Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(10) = "Cantidad": CRParametros(10) = Format(Campo(0).Text, "$###,###,##0.00")
    TCRParametros(11) = "Categoria": CRParametros(11) = Categoria.Text
    TCRParametros(12) = "Agrupado": CRParametros(12) = Agrupado.Text
    TCRParametros(13) = "Orden": CRParametros(13) = Orden.Text + " " + Orden2.Text
    TCRParametros(14) = "Boletas": CRParametros(14) = Boletas.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: PRESTAMOS MAYORES"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Campo(0).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Boletas.Enabled = True
    Categoria.Enabled = True
    Agrupado.Enabled = True
    Orden.Enabled = True
    Orden2.Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Orden_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Orden_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Orden2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Orden2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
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
Private Sub CargoEstatusBoletas()
    '----- Cargo los diferentes Estatus de las Boletas
    Boletas.Clear
    Boletas.AddItem "TODAS"
    Boletas.AddItem "VIGENTES"
    Boletas.AddItem "REFRENDADAS"
    Boletas.AddItem "ABONO A CAPITAL"
    Boletas.AddItem "CAMBIO A PAGOS"
    Boletas.AddItem "LIQUIDADAS"
    Boletas.AddItem "ADJUDICADAS"
    Boletas.AddItem "CANCELADAS"
    Boletas.AddItem "LIQUIDADAS NORMALMENTE"
    Boletas.AddItem "LIQUIDADAS POR REESTRUCTURA PRESTAMO"
    Boletas.AddItem "LIQUIDADAS TOTALMENTE"
    Boletas.AddItem "LIQUIDADAS POR CAMBIO A TRADICIONAL"
    Boletas.AddItem "CANCELADAS POR ASIGNACION DE NUEVO FOLIO"
    Boletas.AddItem "CANCELADAS POR INCREMENTO DE FOLIO"
    Boletas.AddItem "CANCELADAS VIRTUALMENTE"
    Boletas.ListIndex = 0
End Sub
Private Sub CargaCategorias()
    '----- Cargo Categorías
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Categoria.Clear
       Categoria.AddItem "TODAS LAS CATEGORIAS"
       While Not D0.EOF
             '----- Agrego Categoría
             Categoria.AddItem Format(D0!NoCategoria, "00") + ": " + Trim(D0!NombreCategoria)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub

