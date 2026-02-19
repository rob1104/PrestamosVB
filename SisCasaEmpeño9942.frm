VERSION 5.00
Begin VB.Form MECapturaCodigo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Captura"
   ClientHeight    =   2760
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   8730
   Icon            =   "SisCasaEmpeño9942.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   8730
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Datos 
      Height          =   315
      Index           =   1
      Left            =   1500
      TabIndex        =   0
      Top             =   840
      Width           =   7155
   End
   Begin VB.CommandButton CatProductos 
      Height          =   315
      Left            =   3300
      Picture         =   "SisCasaEmpeño9942.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      ToolTipText     =   "Despliega Catálogo de Productos"
      Top             =   1200
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1500
      TabIndex        =   1
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Label DClasificacion 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1500
      TabIndex        =   11
      Top             =   480
      Width           =   7155
   End
   Begin VB.Label Label2 
      Caption         =   "Clasificación:"
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   540
      Width           =   1635
   End
   Begin VB.Label Label1 
      Caption         =   "Sub Clasificación:"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   900
      Width           =   1755
   End
   Begin VB.Label Existencia 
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
      ForeColor       =   &H000080FF&
      Height          =   675
      Left            =   6240
      TabIndex        =   8
      Top             =   1980
      Width           =   2415
   End
   Begin VB.Label Valores 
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
      ForeColor       =   &H000080FF&
      Height          =   675
      Left            =   3720
      TabIndex        =   7
      Top             =   1980
      Width           =   2475
   End
   Begin VB.Label NombreCodigo 
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H000080FF&
      Height          =   735
      Left            =   3720
      TabIndex        =   6
      Top             =   1200
      Width           =   4935
   End
   Begin VB.Label Label3 
      Caption         =   "No. Código:"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1260
      Width           =   1755
   End
   Begin VB.Label Label8 
      Caption         =   "[ESC] para Cancelar"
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
      Left            =   120
      TabIndex        =   4
      Top             =   2340
      Width           =   3315
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE MOVIMIENTOS DE INVENTARIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   60
      TabIndex        =   3
      Top             =   120
      Width           =   8595
   End
End
Attribute VB_Name = "MECapturaCodigo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaCodigo
'   ARCHIVO     : SisCasaEmpeño9942.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: CAPTURA DE DETALLE DE MOVIMIENTOS DE INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VExistencia As Long
Dim Porcentaje As Double
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CodigoPASO = 0
       DescripcionPASO = ""
       CantidadPASO = 0
       NoSubClasificacionPASO = 0
       UnidadMedidaPASO = 0
       CostoPASO = 0
       PrecioPASO = 0
       ProveedorPASO = 0
       Unload Me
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
          '----- Valido que el Código de Producto NO este en el Buffer de Captura
          Set D0 = New ADODB.Recordset
          Sql = "SELECT * FROM MovimientosBUFFER WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                      "NoSubClasificacion = " & DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text) & " AND " & _
                                                      "NoCodigo = " & Val(Campo(0).Text)
          D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = False Then
             MensajeError "Código de Producto YA existente en el Movimiento de Inventario que esta editando"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que exista el Código de Producto
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                           "NoSubClasificacion = " & DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text) & " AND " & _
                                                           "NoCodigo = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "Código de Producto NO existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          Else
             NombreCodigo.Caption = IIf(IsNull(D1!Descripcion), "", Trim(D1!Descripcion))
             NoSubClasificacionPASO = IIf(IsNull(D1!NoSubClasificacion), 0, D1!NoSubClasificacion)
             UnidadMedidaPASO = IIf(IsNull(D1!UnidadMedida), 0, D1!UnidadMedida)
             ProveedorPASO = IIf(IsNull(D1!NoProveedor), 0, D1!NoProveedor)
             CostoPASO = IIf(IsNull(D1!Costo), 0, D1!Costo)
             If Porcentaje <> 0 Then
                PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio * (1 + (Porcentaje / 100)))
             Else
                PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio)
             End If
             DatosProducto
          End If
          '----- Valido Existencia del Producto en caso de ser SALIDA
          If TipoMovimientoPASO = "S" Then
             VExistencia = DameExistenciaProducto(NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text), Val(Campo(0).Text))
             If VExistencia < 1 Then
                Mensaje "El Producto NO TIENE Existencia: " & VExistencia & Salto & "Favor de Verificar"
                Campo(0).SetFocus
                Exit Sub
             End If
          End If
          '----- Actualizo Valores
          CodigoPASO = Val(Campo(0).Text)
          DescripcionPASO = NombreCodigo.Caption
          CantidadPASO = 1
          Unload Me
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub CatProductos_Click()
    '----- Catálogo de Productos
    VarPaso11 = ""
    VarPaso12 = ""
    SqlCargaNUME = ""
    SqlCargaALFA = ""
    NoSubClasificacionPASO = DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text)
    MEMuestraCatalogoProductos.LFecha.Visible = True
    MEMuestraCatalogoProductos.Fecha(0).Visible = True
    MEMuestraCatalogoProductos.CatFechas(0).Visible = True
    MEMuestraCatalogoProductos.Show 1
    DoEvents
    '----- Valido Producto
    If VarPaso11 = "" Then
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que el Código de Producto NO este en el Buffer de Captura
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                "NoSubClasificacion = " & DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text) & " AND " & _
                                                "NoCodigo = " & Val(VarPaso11)
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       MensajeError "Código de Producto YA existente en el Movimiento de Inventario que esta editando"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Actualizo Valores
    Campo(0).Text = Val(VarPaso11)
    NombreCodigo.Caption = VarPaso12
    '----- Valido que exista el Código de Producto
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & NoClasificacionPASO & " AND " & _
                                                     "NoSubClasificacion = " & DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text) & " AND " & _
                                                     "NoCodigo = " & Val(Campo(0).Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       MensajeError "Código de Producto NO existente"
       Campo(0).Text = ""
       Campo(0).SetFocus
       Exit Sub
    Else
       NombreCodigo.Caption = IIf(IsNull(D1!Descripcion), "", Trim(D1!Descripcion))
       NoSubClasificacionPASO = IIf(IsNull(D1!NoSubClasificacion), 0, D1!NoSubClasificacion)
       UnidadMedidaPASO = IIf(IsNull(D1!UnidadMedida), 0, D1!UnidadMedida)
       ProveedorPASO = IIf(IsNull(D1!NoProveedor), 0, D1!NoProveedor)
       CostoPASO = IIf(IsNull(D1!Costo), 0, D1!Costo)
       If Porcentaje <> 0 Then
          PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio * (1 + (Porcentaje / 100)))
       Else
          PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio)
       End If
       DatosProducto
    End If
    '----- Valido Existencia del Producto en caso de ser SALIDA
    If TipoMovimientoPASO = "S" Then
       VExistencia = DameExistenciaProducto(NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text), Val(Campo(0).Text))
       If VExistencia < 1 Then
          Mensaje "El Producto NO TIENE Existencia: " & VExistencia & Salto & "Favor de Verificar"
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Actualizo Valores
    CodigoPASO = Val(Campo(0).Text)
    DescripcionPASO = NombreCodigo.Caption
    CantidadPASO = 1
    Unload Me
End Sub
Private Sub Datos_Click(Index As Integer)
    If Index = 0 Then
       CargoSubClasificaciones
    End If
End Sub
Private Sub Datos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CodigoPASO = 0
       DescripcionPASO = ""
       CantidadPASO = 0
       NoSubClasificacionPASO = 0
       UnidadMedidaPASO = 0
       CostoPASO = 0
       PrecioPASO = 0
       ProveedorPASO = 0
       Unload Me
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
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 10
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    '----- Pongo Datos en Campos
    If NoClasificacionPASO <> 0 Then
       DClasificacion.Caption = DameDescripcionClasificacion(NoClasificacionPASO)
    End If
    If NoSubClasificacionPASO <> 0 Then
       Datos(1).Text = DameDescripcionSubClasificacion(NoClasificacionPASO, NoSubClasificacionPASO)
    End If
    NombreCodigo.Caption = Trim(DescripcionPASO)
    Campo(0).Text = CodigoPASO
    If Val(Campo(0).Text) <> 0 Then
       DatosProducto
    End If
    DoEvents
    Screen.MousePointer = 0
End Sub
Private Sub DatosProducto()
    '----- Obtengo Costo, Precio y Existencia del Producto
    If Porcentaje <> 0 Then
       Valores.Caption = "Costo: " & Format(DameCostoProducto(Val(Campo(0).Text), NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text)), "$###,##0.00") & Salto & Salto & _
                         "Precio: " & Format(DamePrecioProducto(Val(Campo(0).Text), NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text)) * (1 + (Porcentaje / 100)), "$###,##0.00")
    Else
       Valores.Caption = "Costo: " & Format(DameCostoProducto(Val(Campo(0).Text), NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text)), "$###,##0.00") & Salto & Salto & _
                         "Precio: " & Format(DamePrecioProducto(Val(Campo(0).Text), NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text)), "$###,##0.00")
    End If
    Existencia.Caption = "Existencia Actual: " & DameExistenciaProducto(NoClasificacionPASO, DameNumeroSubClasificacion(NoClasificacionPASO, Datos(1).Text), Val(Campo(0).Text))
    DoEvents
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    Datos(1).Clear
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & NoClasificacionPASO & " " & _
                                                        "ORDER BY NoSubClasificacion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(1).AddItem Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(1).ListIndex = 0
    End If
End Sub


