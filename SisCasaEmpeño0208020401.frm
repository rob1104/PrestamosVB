VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesOperativosInventario 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Operativos: Inventario de Boletas"
   ClientHeight    =   2160
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9945
   Icon            =   "SisCasaEmpeño0208020401.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   9945
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   9855
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   300
         Width           =   8655
      End
      Begin VB.Label Label3 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1935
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
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   1740
      Width           =   9855
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   1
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
      Left            =   120
      Top             =   2400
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
            Picture         =   "SisCasaEmpeño0208020401.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020401.frx":2EC6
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
Attribute VB_Name = "MBReportesOperativosInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesOperativosInventario
'   ARCHIVO     : SisCasaEmpeño0208020401.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: OPERATIVOS: INVENTARIO DE BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 02-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDescripcion As String
Dim VCliente As String
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
Private Sub Form_Load()
    '----- Cargo Categorías Préstamos
    CargaCategoriasPrestamos
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    CategoriaPrestamo.Enabled = False
    DoEvents
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteInventarioBUFFER")
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Vigentes
    If Trim(CategoriaPrestamo.Text) = "TODAS" Then
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Estatus = 'PE' " & _
                                              "ORDER BY Folio"
    Else
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "NoCategoria = " & Val(Left(CategoriaPrestamo.Text, 3)) & " AND " & _
                                              "Estatus = 'PE' " & _
                                              "ORDER BY Folio"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "INVENTARIO DE BOLETAS  ", Avance, Contador / Registros, True
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio))
             '----- Obtengo Cliente
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Inicializo Valores
             VCapitalCobrado = 0: VInteresCobrado = 0
             '----- Inicializo Valores
             VCapitalCobrado = 0
             VInteresCobrado = 0
             '----- Separo Valores de Pagos y Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Obtengo Capital Cobrado
                InteresPASO = 0: ImportePASO = 0: AjustePASO = 0
                VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D1!Folio)
                '----- Obtengo Interes Cobrado
                VInteresCobrado = InteresPASO
             End If
             '----- Inserto Datos en Buffer
             Sql = "INSERT INTO ReporteInventarioBUFFER(Folio, Cliente, Descripcion, Total, NoCategoria, NombreCategoria, Capital, Interes, CapitalCobrado, InteresCobrado, TipoPrestamo) " & _
                   "VALUES(" & D1!Folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D1!Prestamo + D1!Interes & ", " & D1!NoCategoria & ", '" & DameNombreCategoria(D1!NoCategoria) & "', " & _
                   D1!Prestamo & ", " & D1!Interes & ", " & VCapitalCobrado & ", " & VInteresCobrado & ", '" & D1!TipoPrestamo & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteInventarioBUFFER ORDER BY Folio"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       '----- Reporte de Inventario
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 7
       VCRReporte = "Sicae0208020401.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "INVENTARIO DE BOLETAS"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: INVENTARIO DE BOLETAS"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    CategoriaPrestamo.Enabled = True
    SwSALIR = 0
    CategoriaPrestamo.SetFocus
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
Private Sub CargaCategoriasPrestamos()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaPrestamo.Clear
       CategoriaPrestamo.AddItem "TODAS"
       While Not D1.EOF
             '----- Agrego Categoría de Préstamo
             CategoriaPrestamo.AddItem Format(D1!NoCategoria, "000") + ": " + Trim(D1!NombreCategoria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    CategoriaPrestamo.ListIndex = 0
End Sub
