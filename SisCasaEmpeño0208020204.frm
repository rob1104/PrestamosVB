VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesAdjudicacionFacturas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Adjudicación: Facturas"
   ClientHeight    =   2295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9840
   Icon            =   "SisCasaEmpeño0208020204.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   9840
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton FechasEnajenacion 
      Height          =   315
      Left            =   3480
      Picture         =   "SisCasaEmpeño0208020204.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      TabStop         =   0   'False
      ToolTipText     =   "Muestra Lista de Fechas de Adjudicación"
      Top             =   480
      Width           =   375
   End
   Begin VB.ComboBox TipoAdjudicacion 
      Height          =   315
      Left            =   5520
      TabIndex        =   4
      Top             =   480
      Width           =   2955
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
      Left            =   3600
      ScaleHeight     =   315
      ScaleWidth      =   6015
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   1740
      Width           =   6075
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   1800
      TabIndex        =   6
      Top             =   1200
      Width           =   7875
   End
   Begin VB.ComboBox Proveedor 
      Height          =   315
      Left            =   1800
      TabIndex        =   5
      Top             =   840
      Width           =   7935
   End
   Begin VB.CommandButton CatFechas 
      Height          =   315
      Index           =   0
      Left            =   3060
      Picture         =   "SisCasaEmpeño0208020204.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      ToolTipText     =   "Muestra Calendario"
      Top             =   480
      Width           =   315
   End
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1800
      TabIndex        =   8
      Top             =   1680
      Width           =   1635
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   1635
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   0
      Top             =   120
      Width           =   1935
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
      Left            =   1800
      TabIndex        =   1
      Top             =   480
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.Label Label5 
      Caption         =   "Tipo Adjudicación:"
      Height          =   195
      Left            =   4080
      TabIndex        =   14
      Top             =   540
      Width           =   2355
   End
   Begin VB.Label Label1 
      Caption         =   "Concepto Factura:"
      Height          =   195
      Left            =   180
      TabIndex        =   12
      Top             =   1260
      Width           =   1935
   End
   Begin VB.Label LFecha 
      Caption         =   "Proveedor:"
      Height          =   195
      Index           =   1
      Left            =   180
      TabIndex        =   11
      Top             =   900
      Width           =   2115
   End
   Begin VB.Label LFecha 
      Caption         =   "Fecha Adjudicación:"
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   10
      Top             =   540
      Width           =   1935
   End
   Begin VB.Label Titulo1 
      Caption         =   "Número de Factura:"
      Height          =   195
      Left            =   180
      TabIndex        =   9
      Top             =   180
      Width           =   1935
   End
End
Attribute VB_Name = "MBReportesAdjudicacionFacturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAdjudicacionFacturas
'   ARCHIVO     : SisCasaEmpeño0208020204.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: ADJUDICACION: FACTURAS
'   FECHA INICIO: 20-OCT-2011
'   FECHA U.MOD.: 20-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim CLetras As String
Dim ValorFactura As Double
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
Dim VBonificaciones As Double
Dim VRazonSocial As String
Dim VCalle As String
Dim VMunicipio As String
Dim VRFC As String
Dim VCodigoPostal As String
Private Sub Aceptar_Click()
    '----- Valido Número de Factura
    If Vacio(Campo(0).Text) = "SI" Then
       MensajeError "Número de Factura Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Concepto de Factura
    If Vacio(Campo(1).Text) = "SI" Then
       MensajeError "Concepto de Factura Inválido"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Calculando Adjudicación
    ValorFactura = CalculoValorFactura()
    '----- Impresión de Factura
    Mensaje "Favor de Poner la FACTURA DE ADJUDICACION en la Impresora de Boletas"
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM FacturaBUFFER")
    '----- Obtengo Letras del Total
    CLetras = Left(MNLetters(ValorFactura), 120)
    '----- Obtegno Datos del Proveedor
    VRazonSocial = DameDatosProveedorAdjudicaciones(DameNumeroProveedorAdjudicacion(Proveedor.Text), "RAZON")
    VCalle = DameDatosProveedorAdjudicaciones(DameNumeroProveedorAdjudicacion(Proveedor.Text), "CALLE")
    VMunicipio = DameDatosProveedorAdjudicaciones(DameNumeroProveedorAdjudicacion(Proveedor.Text), "MUNICIPIO")
    VRFC = DameDatosProveedorAdjudicaciones(DameNumeroProveedorAdjudicacion(Proveedor.Text), "RFC")
    VCodigoPostal = DameDatosProveedorAdjudicaciones(DameNumeroProveedorAdjudicacion(Proveedor.Text), "CODIGO")
    '----- Inserto Datos en Buffer de Impresión
    Sql = "INSERT INTO FacturaBUFFER(NoFactura, Letrero01, Letrero02, Letrero03, Letrero04, Letrero05, Letrero06, Dia, Mes, Anio, Total, Letras) " & _
          "VALUES('" & Campo(0).Text & "', '" & VRazonSocial & "', '" & VCalle & "', '" & VMunicipio & "', '" & VRFC & "', '" & VCodigoPostal & "', '" & _
          Campo(1).Text & "', " & Format(Fecha(0).Text, "dd") & ", " & Format(Fecha(0).Text, "mm") & ", " & Format(Fecha(0).Text, "yyyy") & ", " & ValorFactura & ", '" & _
          CLetras & "')"
    SBUFFER.Execute (Sql)
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM FacturaBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Adjudicaciones
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 0
       VCRReporte = "Sicae0208020204.RPT"
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: FACTURA DE ADJUDICACIONES"
       MBReporteGeneral.Show 1
    End If
    Unload Me
    Exit Sub
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    Unload Me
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
Private Sub FechasEnajenacion_Click()
    '----- Lista de Fechas de Adjudicación
    FechaPASO = ""
    MBDespliegaFoliosAdjudicados.Show 1
    If Vacio(FechaPASO) = "N" Then
       Fecha(0).Text = FechaPASO
    End If
    Fecha(0).SetFocus
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Proveedores Capturados
    If Vacio(Proveedor.Text) = "S" Then
       Mensaje "NO puede haber FACTURAS DE ADJUDICACION si no existe al" & Salto & _
               "menos un Proveedor dado de alta en el Catálogo"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 20
    Campo(1).MaxLength = 80
    Campo(1).Text = "1 LOTE DE ORO"
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Determino Tipo de Adjudicación
    TipoAdjudicacion.AddItem "ORO"
    TipoAdjudicacion.AddItem "APARATOS"
    TipoAdjudicacion.ListIndex = 0
    '----- Cargo Proveedores
    CargoProveedores
    Screen.MousePointer = 0
End Sub
Private Sub Proveedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Proveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoAdjudicacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoAdjudicacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Function CalculoValorFactura() As Double
    '----- Calculo el Valor de la Factura de Adjudicaciones
    CalculoValorFactura = 0
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Adjudicados
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "NoCategoria IN (" & IIf(TipoAdjudicacion.Text = "ORO", "1,2,3,4,6,7", "5") & ") AND " & _
                                           "Estatus = 'EN' AND " & _
                                           "FechaEnajenacion = '" & Format(Fecha(0).Text, "yyyymmdd") & "' " & _
                                           "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CALCULO ADJUDICACION  ", Avance, Contador / Registros, True
             '----- Separo Valores de Pagos y Tradicional
             VCapitalCobrado = 0: VInteresCobrado = 0
             If D1!TipoPrestamo = "PF" Then
                '----- Obtengo Capital Cobrado
                InteresPASO = 0: ImportePASO = 0: AjustePASO = 0
                VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D1!Folio)
                '----- Obtengo Interes Cobrado
                VInteresCobrado = InteresPASO
             End If
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D1!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D1!Folio)
                VBonificaciones = VBonificaciones + VCapitalCobrado + VInteresCobrado
             End If
             '----- Acumulo Valores de Factura
             CalculoValorFactura = CalculoValorFactura + (D1!Prestamo + D1!Almacenaje + D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres) - VBonificaciones
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Function
Private Sub CargoProveedores()
    '----- Se Cargan todos los Proveedores de Adjudicaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProveedoresAdjudicaciones ORDER BY RazonSocial"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Proveedor.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Proveedor.AddItem Trim(D0!RazonSocial)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Proveedor.ListIndex = 0
    End If
End Sub

