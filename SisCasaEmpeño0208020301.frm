VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesAuditoriaInventarioDesglosado 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Opciones: Reportes: Auditoría: Inventario Desglosado"
   ClientHeight    =   2160
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9330
   Icon            =   "SisCasaEmpeño0208020301.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   9255
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   300
         Width           =   8115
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
      ScaleWidth      =   9195
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   1740
      Width           =   9255
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9330
      _ExtentX        =   16457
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
            Picture         =   "SisCasaEmpeño0208020301.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020301.frx":2EC6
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
Attribute VB_Name = "MBReportesAuditoriaInventarioDesglosado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*******************************************************************************************
'
'   FORMA       : MBReportesAuditoriaInventarioDesglosado
'   ARCHIVO     : SisCasaEmpeño0208020301.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: INVENTARIO DESGLOSADO DE BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 05-JUL-2011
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
    '----- Calculo Ajuste con Cartera
    VSaldoFinalCapitalGLOBAL = 0
    VSaldoFinalInteresGLOBAL = 0
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteInventarioBUFFER")
    Set D0 = New ADODB.Recordset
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
             UpdateStatus NARANJA, "INVENTARIO DESGLOSADO  ", Avance, Contador / Registros, True
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!Folio))
             '----- Obtengo Cliente
             VCliente = DameNombreCliente(D0!NoCliente)
             '----- Separo Valores de Pagos y Tradicional
             If D0!TipoPrestamo = "PF" Then
                '----- Obtengo Capital Cobrado
                InteresPASO = 0: ImportePASO = 0: AjustePASO = 0
                VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D0!Folio)
                '----- Obtengo Interes Cobrado
                VInteresCobrado = InteresPASO
                '----- Valores de Pagos
                PValores(1) = D0!Prestamo
                PValores(2) = D0!Interes
                PValores(3) = D0!Prestamo + D0!Interes
                PValores(4) = VCapitalCobrado
                PValores(5) = VInteresCobrado
                PValores(6) = VCapitalCobrado + VInteresCobrado
                PValores(7) = 1
                PValores(8) = 0
                PValores(9) = 0
                PValores(10) = 0
                PValores(11) = 0
                PValores(12) = 0
                PValores(13) = 0
                PValores(14) = 0
             Else
                '----- Inicializo Valores
                VCapitalCobrado = 0
                VInteresCobrado = 0
                '----- Valores de Tradicional
                PValores(1) = 0
                PValores(2) = 0
                PValores(3) = 0
                PValores(4) = 0
                PValores(5) = 0
                PValores(6) = 0
                PValores(7) = 0
                PValores(8) = D0!Prestamo
                PValores(9) = D0!Interes
                PValores(10) = D0!Prestamo + D0!Interes
                PValores(11) = VCapitalCobrado
                PValores(12) = VInteresCobrado
                PValores(13) = VCapitalCobrado + VInteresCobrado
                PValores(14) = 1
             End If
             '----- Inserto Datos en Buffer
             Sql = "INSERT INTO ReporteInventarioBUFFER(Folio, Cliente, Descripcion, NoCategoria, NombreCategoria, Capital, Interes, CapitalCobrado, InteresCobrado, TipoPrestamo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16) " & _
                   "VALUES(" & D0!Folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!NoCategoria & ", '" & DameNombreCategoria(D0!NoCategoria) & "', " & D0!Prestamo & ", " & D0!Interes & ", " & VCapitalCobrado & ", " & VInteresCobrado & ", '" & D0!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ", " & PValores(13) & ", " & PValores(14) & ", " & VSaldoFinalCapitalGLOBAL & ", " & VSaldoFinalInteresGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteInventarioBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Inventario Desglosado de Boletas
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 7
       VCRReporte = "Sicae0208020301.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "INVENTARIO DESGLOSADO DE BOLETAS"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: INVENTARIO DESGLOSADO DE BOLETAS"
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

