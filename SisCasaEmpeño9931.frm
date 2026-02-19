VERSION 5.00
Begin VB.Form MECapturaCodigosElectronicos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Captura"
   ClientHeight    =   3780
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   8745
   Icon            =   "SisCasaEmpeño9931.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   8745
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Datos 
      Height          =   315
      Index           =   0
      Left            =   1500
      TabIndex        =   0
      Top             =   480
      Width           =   7155
   End
   Begin VB.ComboBox Datos 
      Height          =   315
      Index           =   1
      Left            =   1500
      TabIndex        =   1
      Top             =   840
      Width           =   7155
   End
   Begin VB.CommandButton CatProductos 
      Height          =   315
      Left            =   3300
      Picture         =   "SisCasaEmpeño9931.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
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
      TabIndex        =   2
      Top             =   1200
      Width           =   1695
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
      Left            =   6180
      TabIndex        =   8
      Top             =   3000
      Width           =   2475
   End
   Begin VB.Label NombreCodigo 
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H000080FF&
      Height          =   1695
      Left            =   3720
      TabIndex        =   7
      Top             =   1200
      Width           =   4935
   End
   Begin VB.Label Label3 
      Caption         =   "No. Código:"
      Height          =   195
      Left            =   120
      TabIndex        =   6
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
      TabIndex        =   5
      Top             =   3420
      Width           =   3315
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE CODIGO DE PRODUCTO PARA VENTA"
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
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   8535
   End
End
Attribute VB_Name = "MECapturaCodigosElectronicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaCodigosElectronicos
'   ARCHIVO     : SisCasaEmpeño9931.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: CAPTURA DE CODIGO DE PRODUCTO PARA VENTA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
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
       NoClasificacionPASO = 0
       NoSubClasificacionPASO = 0
       NoCodigoPASO = 0
       DescripcionPASO = ""
       PrecioPASO = 0
       CantidadPASO = 0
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
          Sql = "SELECT * FROM DetallesElectronicosBUFFER WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                               "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " AND " & _
                                                               "NoCodigo = " & Val(Campo(0).Text)
          D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = False Then
             MensajeError "Código de Producto YA existente en Línea de Captura"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que exista el Código de Producto
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                           "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " AND " & _
                                                           "NoCodigo = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "Código de Producto NO existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          Else
             NoClasificacionPASO = IIf(IsNull(D1!NoClasificacion), 0, D1!NoClasificacion)
             NoSubClasificacionPASO = IIf(IsNull(D1!NoSubClasificacion), 0, D1!NoSubClasificacion)
             PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio)
             DescripcionPASO = IIf(IsNull(D1!Descripcion), 0, D1!Descripcion)
             DatosProducto
          End If
          '----- Valido Existencia del Producto
          If DameExistenciaProducto(DameNumeroClasificacion(Datos(0).Text), DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text), Val(Campo(0).Text)) < 1 Then
             Mensaje "El Código de Producto NO está en Inventario" & Salto & _
                     "Favor de Verificar"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Actualizo Valores
          NoCodigoPASO = Val(Campo(0).Text)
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
    '----- Catálogo de Productos en INVENTARIO
    VarPaso11 = ""
    VarPaso12 = ""
    SqlCargaNUME = "SELECT SICAEInventario.NoClasificacion, SICAEInventario.NoSubClasificacion, SICAEInventario.NoCodigo, " & _
                   "SICAECatalogoProductos.Descripcion, SICAECatalogoProductos.Precio, SICAECatalogoProductos.CodigoBarra, " & _
                   "SICAEInventario.Cantidad " & _
                   "FROM SICAEInventario " & _
                   "INNER JOIN SICAECatalogoProductos ON SICAEInventario.NoClasificacion = SICAECatalogoProductos.NoClasificacion AND " & _
                                                        "SICAEInventario.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion AND " & _
                                                        "SICAEInventario.NoCodigo = SICAECatalogoProductos.NoCodigo " & _
                   "WHERE SICAEInventario.NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                         "SICAEInventario.NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " " & _
                   "ORDER BY SICAEInventario.NoCodigo"
    SqlCargaALFA = "SELECT SICAEInventario.NoClasificacion, SICAEInventario.NoSubClasificacion, SICAEInventario.NoCodigo, " & _
                   "SICAECatalogoProductos.Descripcion, SICAECatalogoProductos.Precio, SICAECatalogoProductos.CodigoBarra, " & _
                   "SICAEInventario.Cantidad " & _
                   "FROM SICAEInventario " & _
                   "INNER JOIN SICAECatalogoProductos ON SICAEInventario.NoClasificacion = SICAECatalogoProductos.NoClasificacion AND " & _
                                                        "SICAEInventario.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion AND " & _
                                                        "SICAEInventario.NoCodigo = SICAECatalogoProductos.NoCodigo " & _
                   "WHERE SICAEInventario.NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                         "SICAEInventario.NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " " & _
                   "ORDER BY SICAECatalogoProductos.Descripcion"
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
    '----- Actualizo Valores
    Campo(0).Text = Val(VarPaso11)
    Campo(0).SelStart = Len(Campo(0).Text)
    Campo(0).SetFocus
    NombreCodigo.Caption = VarPaso12
    Campo(0).SetFocus
    Campo(0).BackColor = YELLOW
    Campo(0).SelStart = 0
    Campo(0).SelLength = Len(Campo(0).Text)
    '----- Valido que el Código de Producto NO este en el Buffer de Captura
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                         "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " AND " & _
                                                         "NoCodigo = " & Val(VarPaso11)
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       MensajeError "Código de Producto YA existente en la línea de Captura"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que exista el Código de Producto
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " AND " & _
                                                     "NoSubClasificacion = " & DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text) & " AND " & _
                                                     "NoCodigo = " & Val(Campo(0).Text)
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       MensajeError "Código de Producto NO existente"
       Campo(0).Text = ""
       Campo(0).SetFocus
       Exit Sub
    Else
       NoClasificacionPASO = IIf(IsNull(D1!NoClasificacion), 0, D1!NoClasificacion)
       NoSubClasificacionPASO = IIf(IsNull(D1!NoSubClasificacion), 0, D1!NoSubClasificacion)
       PrecioPASO = IIf(IsNull(D1!Precio), 0, D1!Precio)
       DescripcionPASO = IIf(IsNull(D1!Descripcion), 0, D1!Descripcion)
       DatosProducto
    End If
    '----- Valido Existencia de Código de Producto
    If DameExistenciaProducto(DameNumeroClasificacion(Datos(0).Text), DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text), Val(Campo(0).Text)) < 1 Then
       Mensaje "El Código de Producto NO está en Inventario" & Salto & _
               "Favor de Verificar"
       Campo(0).Text = ""
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Transfiero Valores
    NoCodigoPASO = Val(Campo(0).Text)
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
       NoClasificacionPASO = 0
       NoSubClasificacionPASO = 0
       NoCodigoPASO = 0
       DescripcionPASO = ""
       PrecioPASO = 0
       CantidadPASO = 0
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
    '----- Cargo Clasificacion y SubClasificaciones
    CargoClasificaciones
    CargoSubClasificaciones
    '----- Pongo Datos en Campos
    If NoClasificacionPASO <> 0 Then
       Datos(0).Text = Format(NoClasificacionPASO, "000") + ": " + DameDescripcionClasificacion(NoClasificacionPASO)
    End If
    If NoSubClasificacionPASO <> 0 Then
       Datos(1).Text = Format(NoSubClasificacionPASO, "000") + ": " + DameDescripcionSubClasificacion(NoClasificacionPASO, NoSubClasificacionPASO)
    End If
    NombreCodigo.Caption = Trim(DescripcionPASO)
    Campo(0).Text = NoCodigoPASO
    If Val(Campo(0).Text) <> 0 Then
       DatosProducto
    End If
    DoEvents
    Screen.MousePointer = 0
End Sub
Private Sub DatosProducto()
    '----- Obtengo Existencia del Producto
    Existencia.Caption = "Existencia Actual: " & DameExistenciaProducto(DameNumeroClasificacion(Datos(0).Text), DameNumeroSubClasificacion(DameNumeroClasificacion(Datos(0).Text), Datos(1).Text), Val(Campo(0).Text))
    DoEvents
End Sub
Private Sub CargoClasificaciones()
    Datos(0).Clear
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Trim(D0!Descripcion)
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
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & DameNumeroClasificacion(Datos(0).Text) & " " & _
                                                        "ORDER BY Descripcion"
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

