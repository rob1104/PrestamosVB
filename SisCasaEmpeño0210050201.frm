VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MEUtileriasInterfasesExportacionSalidas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Interfases: Exportación de Salidas de Inventario"
   ClientHeight    =   1890
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10425
   Icon            =   "SisCasaEmpeño0210050201.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   10425
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Sucursal 
      Height          =   315
      Left            =   4500
      TabIndex        =   1
      Top             =   1020
      Width           =   5835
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
      ScaleWidth      =   10215
      TabIndex        =   4
      Top             =   1440
      Width           =   10275
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1860
      TabIndex        =   0
      Top             =   1020
      Width           =   1125
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10425
      _ExtentX        =   18389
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
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   13
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":24B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":27CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":2AE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050201.frx":2F3A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label8 
      Caption         =   "Sucursal Destino:"
      Height          =   195
      Left            =   3180
      TabIndex        =   5
      Top             =   1080
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "No. Salida Inventario:"
      Height          =   195
      Left            =   180
      TabIndex        =   3
      Top             =   1080
      Width           =   2655
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MEUtileriasInterfasesExportacionSalidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*******************************************************************************************************
'
'   FORMA       : MEUtileriasInterfasesExportacionSalidas
'   ARCHIVO     : SisCasaEmpeño0210050201.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: INTERFASES: EXPORTACION DE SALIDAS DE INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*******************************************************************************************************
Option Explicit
Dim SwInicio As Integer
Dim SwERROR As Integer
Dim VDatos01 As String
Dim VDatos02 As String
Dim VDatos03 As String
Dim VArchivo As String
Dim SWLectura As Boolean
Dim VProducto01 As Integer
Dim VProducto02 As Double
Dim VProducto03 As Double
Dim VProducto04 As String
Dim VProducto05 As String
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
Private Sub Form_Activate()
    If SwInicio = 1 Then
       SwERROR = 0
       '----- Verifico si falta algun Catálogo
       Select Case SwERROR
              Case Is = 1
                   MensajeError "NO puede haber Captura de Movimientos de Salidas de Inventario porque no hay Sucursales dadas de Alta"
                   Screen.MousePointer = 0
                   Unload Me
                   Exit Sub
       End Select
       SwInicio = 0
    End If
End Sub
Private Sub Form_Load()
    SwInicio = 1
    '----- Cargo Sucursales
    CargoSucursales
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 10
    Avance.Cls
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Valido que exista Salida de Inventario
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S' AND " & _
                                                                "NoMovimiento = " & Val(Campo(0).Text) & " AND " & _
                                                                "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic&
    If Datavacio(D1, "") = True Then
       Mensaje "Número de Salida de Inventario NO Existente"
       Campo(0).Text = ""
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Campo(0).Enabled = False
    Sucursal.Enabled = False
    DoEvents
    '----- Exportación de Salidas de Inventario
    If Siono("Desea Continuar con la Exportación de Salidas de Inventario ?") = True Then
       '----- Genero Nombre de Archivo
       VArchivo = "SALIDA " & Format(Campo(0).Text, "000000") & " " & Format(Format(FechaSISTEMA, "dd mmm yyyy"), ">") & " " & Trim(Sucursal.Text) & ".TXT"
       '----- Valido si existe el archivo y lo borro
       If Dir(RutaEXPORTADOS + VArchivo) <> "" Then
          Kill RutaEXPORTADOS + VArchivo
       End If
       '----- Obtengo Datos Generales de la Salida de Inventario
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S' AND " & _
                                                                   "NoMovimiento = " & Val(Campo(0).Text) & " AND " & _
                                                                   "Estatus = 'A'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic&
       If Datavacio(D1, "") = False Then
          '----- Genero línea de Datos Generales
          VDatos01 = "GENS" & _
                     Trim(D1!FechaMovimiento) & _
                     AjustaIzq(D1!QuienRecibe, 60) & _
                     AjustaIzq(D1!Observacion, 60) & _
                     Format(D1!NoEmpresa, "0000") & _
                     Format(D1!NoCliente, "0000") & _
                     Format(Campo(0).Text, "0000000000")
          '----- Abro Archivo de Texto
          Open RutaEXPORTADOS + VArchivo For Output As #5
          Print #5, VDatos01
          '----- Obtengo Datos del Detalle de la Salida de Inventario
          Set D2 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = 'S' AND " & _
                                                                      "NoMovimiento = " & Val(Campo(0).Text)
          D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic&
          If Datavacio(D2, "") = False Then
             D2.MoveLast
             Registros = D2.RecordCount
             D2.MoveFirst
             Avance.Cls
             Contador = 0
             For I = 1 To Registros
                 '----- Despliego Línea de Avance
                 Contador = Contador + 1
                 UpdateStatus NARANJA, "CODIGO SALIDA INVENTARIO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
                 '----- Inicializo Valores
                 VProducto01 = 0: VProducto02 = 0: VProducto03 = 0: VProducto04 = " ": VProducto05 = " "
                 '----- Obtengo Datos del Catálogo de Productos
                 Set D3 = New ADODB.Recordset
                 Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & D2!NoClasificacion & " AND " & _
                                                                  "NoSubClasificacion = " & D2!NoSubClasificacion & " AND " & _
                                                                  "NoCodigo = " & D2!NoCodigo
                 D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic&
                 If Datavacio(D3, "") = False Then
                    VProducto01 = IIf(IsNull(D3!UnidadMedida), 0, D3!UnidadMedida)
                    VProducto02 = IIf(IsNull(D3!CantidadUM), 0, D3!CantidadUM)
                    VProducto03 = IIf(IsNull(D3!Reorden), 0, D3!Reorden)
                    VProducto04 = IIf(IsNull(D3!Valuador), " ", Trim(D3!Valuador))
                    VProducto05 = IIf(IsNull(D3!Descripcion), " ", Trim(D3!Descripcion))
                 End If
                 '----- Genero Línea de Detalle
                 VDatos02 = "DETS" & _
                            Format(D2!NoClasificacion, "0000") & _
                            Format(D2!NoSubClasificacion, "0000") & _
                            Format(D2!NoProveedor, "0000") & _
                            AjustaIzq(D2!NoCodigo, 10) & _
                            Format(D2!Cantidad, "00000.00") & _
                            Format(D2!Costo, "000000000000.00") & _
                            Format(D2!Precio, "000000000000.00") & _
                            Format(VProducto01, "0000") & _
                            Format(VProducto02, "000000000000.00") & _
                            Format(VProducto02, "000000000000.00") & _
                            AjustaIzq(VProducto04, 30) & _
                            AjustaIzq(VProducto05, 255)
                 Print #5, VDatos02
                 '----- Siguiente Registro
                 D2.MoveNext
             Next I
          End If
          Print #5, "FIN ARCHIVO"
          Close #5
          Avance.Cls
          '----- Termino de Exportación de Salidas de Inventario
          MEMuestraArchivo.Archivo.Caption = RutaEXPORTADOS + VArchivo + Salto + Salto + Salto + "Exportación de Salidas de Inventario TERMINADA con EXITO"
          MEMuestraArchivo.Show 1
          Avance.Cls
       End If
    End If
    '----- Establezco Controles
    Campo(0).Enabled = True
    Sucursal.Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Sucursal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Sucursal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Campo(0).SetFocus
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CargoSucursales()
    '----- Se Cargan todas las Sucursales
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal <> 'CORPORATIVO' ORDER BY NombreSucursal"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Sucursal.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Sucursal.AddItem Trim(D0!NombreSucursal)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Sucursal.ListIndex = 0
    Else
       SwERROR = 1
    End If
End Sub

