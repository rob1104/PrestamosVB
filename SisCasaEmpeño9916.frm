VERSION 5.00
Begin VB.Form MJCapturaConceptosVentaJoyeria 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Ventas de Joyería"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6030
   Icon            =   "SisCasaEmpeño9916.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   6030
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   1140
      TabIndex        =   4
      Top             =   1200
      Width           =   4755
   End
   Begin VB.ComboBox Clasificacion 
      Height          =   315
      Left            =   1140
      TabIndex        =   2
      Top             =   840
      Width           =   1455
   End
   Begin VB.ComboBox CategoriaJoyeria 
      Height          =   315
      Left            =   3840
      TabIndex        =   1
      Top             =   480
      Width           =   2055
   End
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1500
      TabIndex        =   6
      Top             =   1980
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   5
      Top             =   1980
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   3840
      TabIndex        =   3
      Top             =   840
      Width           =   2055
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1140
      TabIndex        =   0
      Top             =   480
      Width           =   1455
   End
   Begin VB.Label LSugerido 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   375
      Left            =   3840
      TabIndex        =   14
      Top             =   2040
      Width           =   2055
   End
   Begin VB.Label LCotizacion 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   375
      Left            =   3840
      TabIndex        =   13
      Top             =   1620
      Width           =   2055
   End
   Begin VB.Label LManual 
      Caption         =   "Concepto:"
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   12
      Top             =   1260
      Width           =   2115
   End
   Begin VB.Label Label2 
      Caption         =   "Clasificación:"
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   900
      Width           =   1755
   End
   Begin VB.Label Label1 
      Caption         =   "Categoría:"
      Height          =   195
      Left            =   2760
      TabIndex        =   10
      Top             =   540
      Width           =   1755
   End
   Begin VB.Label LManual 
      Caption         =   "Importe:"
      Height          =   195
      Index           =   1
      Left            =   2760
      TabIndex        =   9
      Top             =   900
      Width           =   2175
   End
   Begin VB.Label LManual 
      Caption         =   "Cantidad:"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   540
      Width           =   2115
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE CONCEPTOS DE VENTAS DE JOYERIA"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   60
      Width           =   5775
   End
   Begin VB.Label TSugerido 
      Caption         =   "Sugerido:"
      Height          =   195
      Left            =   3000
      TabIndex        =   15
      Top             =   2100
      Width           =   1515
   End
   Begin VB.Label TCotizacion 
      Caption         =   "Cotización:"
      Height          =   195
      Left            =   3000
      TabIndex        =   16
      Top             =   1680
      Width           =   1575
   End
End
Attribute VB_Name = "MJCapturaConceptosVentaJoyeria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJCapturaConceptosVentasJoyeria
'   ARCHIVO     : SisCasaEmpeño9916.frm
'   FUNCION     : OPCIONES: JOYERIA: CAPTURA DE CONCEPTOS DE VENTA DE JOYERIA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCotizacion As Double
Private Sub Aceptar_Click()
    '----- Valido que Cantidad Mayor de CERO
    If Val(Campo(0).Text) = 0 Then
       MensajeError "La Cantidad NO puede ser CERO"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que Cantidad sea Diferente y Mayor de CERO
    If Val(Campo(0).Text) < 0 Then
       MensajeError "La Cantidad NO puede ser MENOR de CERO"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(0).Text) = "SI" Then
       MensajeError "La Cantidad es Inválida porque tiene más de 1 Punto Decimal"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    If SWTipoCaptura = "VENTA" Then
       '----- Valido que Importe sea Diferente y Mayor de CERO
       If Val(StripString(Campo(1).Text)) <= 0 Then
          MensajeError "El Importe NO puede ser MENOR o igual a CERO"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Importe con más de 1 Punto DECIMAL
       If ValidaPuntos(Campo(1).Text) = "SI" Then
          MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
          Campo(1).BackColor = YELLOW
          Campo(1).SelStart = 0
          Campo(1).SelLength = Len(Campo(1).Text)
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido que exista el Concepto de la Venta
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Concepto de Venta Inválido"
          Campo(2).SetFocus
          Exit Sub
       End If
    End If
    '----- Valido que haya Inventario de la Categoría y Clasificación
    If SWTipoCaptura = "VENTA" Then
       If SiAfectaInventarioJoyeria(DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)) = "S" Then
          If ExisteInventarioJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text)) = "NO" Then
             MensajeError "NO Existe Inventario de esta Categoría y Clasificación"
             CategoriaJoyeria.SetFocus
             Exit Sub
          End If
       End If
    End If
    '----- Guardo Valores Temporales
    CantidadPASO = Val(Campo(0).Text)
    ImportePASO = Val(StripString(Campo(1).Text))
    ConceptoPASO = Trim(Campo(2).Text)
    NoCategoriaPASO = DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)
    NoClasificacionPASO = DameNumeroClasificacionJoyeria(Clasificacion.Text)
    CotizacionPASO = DameCotizacionJoyeria(NoSucursalGLOBAL, NoCategoriaPASO, NoClasificacionPASO)
    Unload Me
    Exit Sub
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "##########0.00")
    End If
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO = 0
       NoCategoriaPASO = 0
       NoClasificacionPASO = 0
       ConceptoPASO = ""
       ImportePASO = 0
       CotizacionPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que Cantidad sea Diferente y Mayor de CERO
          If Val(Campo(0).Text) < 0 Then
             MensajeError "La Cantidad NO puede ser MENOR de CERO"
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 1 Then
          '----- Valido que Importe sea Diferente y Mayor de CERO
          If Val(Campo(1).Text) < 0 Then
             MensajeError "El Importe NO puede ser MENOR de CERO"
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       If Index = 2 Then
          '----- Valido que exista el Concepto de la Venta
          If Vacio(Campo(2).Text) = "S" Then
             MensajeError "Concepto de Venta Inválido"
             Campo(2).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    '----- Busco Cotización
    If Index = 0 Then
       If Val(Campo(0).Text) <> 0 Then
          VCotizacion = DameCotizacionJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text))
          Campo(1).Text = Format(Round(Val(Format(VCotizacion * Val(Campo(0).Text), "00000000000.00")), 0), "$###,##0.00")
          LCotizacion.Caption = Format(VCotizacion, "$###,##0.00")
          LCotizacion.Refresh
          LSugerido.Caption = Format(Campo(1).Text, "$###,##0.00")
          LSugerido.Refresh
       End If
    End If
    If Index = 1 Then
       '----- Formateo Valor de Préstamo
       Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
    End If
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Captura de Concepto de Venta de Joyería
    CantidadPASO = 0
    NoCategoriaPASO = 0
    NoClasificacionPASO = 0
    ConceptoPASO = ""
    ImportePASO = 0
    CotizacionPASO = 0
    Unload Me
End Sub
Private Sub CategoriaJoyeria_Click()
    '----- Busco Cotización
    If Val(Campo(0).Text) <> 0 Then
       VCotizacion = DameCotizacionJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text))
       Campo(1).Text = Format(Round(Val(Format(VCotizacion * Val(Campo(0).Text), "00000000000.00")), 0), "$###,##0.00")
       LCotizacion.Caption = Format(VCotizacion, "$###,##0.00")
       LCotizacion.Refresh
       LSugerido.Caption = Format(Campo(1).Text, "$###,##0.00")
       LSugerido.Refresh
    End If
End Sub
Private Sub CategoriaJoyeria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub CategoriaJoyeria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Clasificacion_Click()
    '----- Busco Cotización
    If Val(Campo(0).Text) <> 0 Then
       VCotizacion = DameCotizacionJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text))
       Campo(1).Text = Format(Round(Val(Format(VCotizacion * Val(Campo(0).Text), "00000000000.00")), 0), "$###,##0.00")
       LCotizacion.Caption = Format(VCotizacion, "$###,##0.00")
       LCotizacion.Refresh
       LSugerido.Caption = Format(Campo(1).Text, "$###,##0.00")
       LSugerido.Refresh
    End If
End Sub
Private Sub Clasificacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Clasificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido que haya Inventario de la Categoría y Clasificación
       If SWTipoCaptura = "VENTA" Then
          If SiAfectaInventarioJoyeria(DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)) = "S" Then
             If ExisteInventarioJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text)) = "NO" Then
                MensajeError "NO Existe Inventario de esta Categoría y Clasificación"
                CategoriaJoyeria.SetFocus
                Exit Sub
             End If
          End If
       End If
       '----- Busco Cotización
       If Val(Campo(0).Text) <> 0 Then
          VCotizacion = DameCotizacionJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text))
          Campo(1).Text = Round(Val(Format(VCotizacion * Val(Campo(0).Text), "00000000000.00")), 0)
          LCotizacion.Caption = Format(VCotizacion, "$###,##0.00")
          LCotizacion.Refresh
       End If
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Clasificacion_LostFocus()
     '----- Busco Cotización
     If Val(Campo(0).Text) <> 0 Then
        VCotizacion = DameCotizacionJoyeria(NoSucursalGLOBAL, DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text), DameNumeroClasificacionJoyeria(Clasificacion.Text))
        Campo(1).Text = Round(Val(Format(VCotizacion * Val(Campo(0).Text), "00000000000.00")), 0)
        LCotizacion.Caption = Format(VCotizacion, "$###,##0.00")
        LCotizacion.Refresh
        LSugerido.Caption = Format(Campo(1).Text, "$###,##0.00")
        LSugerido.Refresh
     End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Categorías y Clasificaciones de Joyería
    CargoCategoriasClasificaciones
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Campo(1).MaxLength = 15
    Campo(2).MaxLength = 60
    '----- Defino Valores
    Campo(0).Text = Format(CantidadPASO, "###,##0.00")
    Campo(1).Text = Format(ImportePASO, "$###,###,##0.00")
    Campo(2).Text = Trim(ConceptoPASO)
    If NoCategoriaPASO <> 0 Then CategoriaJoyeria.Text = DameNombreCategoriaJoyeria(NoCategoriaPASO)
    If NoClasificacionPASO <> 0 Then Clasificacion.Text = DameNombreClasificacionJoyeria(NoClasificacionPASO)
    LCotizacion.Caption = DameCotizacionJoyeria(NoSucursalGLOBAL, NoCategoriaPASO, NoClasificacionPASO)
    Screen.MousePointer = 0
End Sub
Private Sub CargoCategoriasClasificaciones()
    '----- Cargo Categorías de Joyería
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria ORDER BY NoCategoriaJoyeria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaJoyeria.Clear
       While Not D1.EOF
             '----- Agrego Categoría de Joyería
             CategoriaJoyeria.AddItem Trim(D1!NombreCategoriaJoyeria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       CategoriaJoyeria.ListIndex = 0
    End If
    '----- Cargo Clasificaciones de Joyería
    Sql = "SELECT * FROM SICAECatalogoClasificacionesJoyeria ORDER BY NoClasificacion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Clasificacion.Clear
       While Not D1.EOF
             '----- Agrego Clasificación de Joyería
             Clasificacion.AddItem Trim(D1!NombreClasificacion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Clasificacion.ListIndex = 0
    End If
End Sub
