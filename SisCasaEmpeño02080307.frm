VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBCatalogosCotizacionDolar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálagos: Cotización de Dólares"
   ClientHeight    =   3450
   ClientLeft      =   2580
   ClientTop       =   1200
   ClientWidth     =   6270
   ClipControls    =   0   'False
   Icon            =   "SisCasaEmpeño02080307.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   3450
   ScaleWidth      =   6270
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   5
      Left            =   2880
      TabIndex        =   5
      Top             =   2640
      Width           =   2055
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   3
      Left            =   780
      TabIndex        =   3
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   4
      Left            =   780
      TabIndex        =   4
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   2
      Left            =   5160
      TabIndex        =   2
      Top             =   1440
      Width           =   975
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   900
      TabIndex        =   0
      Top             =   1440
      Width           =   975
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Index           =   1
      Left            =   2580
      TabIndex        =   1
      Top             =   1440
      Width           =   975
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   300
      Top             =   4500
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
            Picture         =   "SisCasaEmpeño02080307.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080307.frx":2EC6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   6270
      _ExtentX        =   11060
      _ExtentY        =   1588
      ButtonWidth     =   2990
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F9 Salir            "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label Label2 
      Caption         =   "Importe:"
      Height          =   195
      Left            =   2160
      TabIndex        =   17
      Top             =   2700
      Width           =   915
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Límite Máximo C/V"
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
      Left            =   2880
      TabIndex        =   16
      Top             =   2280
      Width           =   2055
   End
   Begin VB.Label Label18 
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   0
      TabIndex        =   15
      Top             =   60
      Width           =   975
   End
   Begin VB.Label Label20 
      Caption         =   "Venta:"
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   3060
      Width           =   915
   End
   Begin VB.Label Label19 
      Caption         =   "Compra:"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   2700
      Width           =   855
   End
   Begin VB.Label Label17 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Límite Inicial"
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
      TabIndex        =   12
      Top             =   2280
      Width           =   1935
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LIMITES DE COMPRA Y VENTA DE DOLARES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   60
      TabIndex        =   11
      Top             =   1920
      Width           =   6075
   End
   Begin VB.Label Label3 
      Caption         =   "Venta:"
      Height          =   195
      Left            =   1980
      TabIndex        =   9
      Top             =   1500
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Compra:"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   1500
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Compra de 1 Dólar:"
      Height          =   195
      Left            =   3720
      TabIndex        =   7
      Top             =   1500
      Width           =   1695
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TIPO DE CAMBIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   60
      TabIndex        =   10
      Top             =   960
      Width           =   6135
   End
   Begin VB.Menu Menu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Menu_Principal_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Menu_Principal_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCatalogosCotizacionDolar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosCotizacionDolar
'   ARCHIVO     : SisCasaEmpeño02080307.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: COTIZACION DEL DOLAR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "########0.00")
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
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    Campo(Index).Text = Format(Campo(Index).Text, "###,##0.00")
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Obtengo Datos de la Cotización del Dólar
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionDolares WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Campo(0).Text = IIf(IsNull(D1!Compra), 0, D1!Compra)
       Campo(1).Text = IIf(IsNull(D1!Venta), 0, D1!Venta)
       Campo(2).Text = IIf(IsNull(D1!Dolar), 0, D1!Dolar)
       Campo(3).Text = IIf(IsNull(D1!LimiteCompra), 0, D1!LimiteCompra)
       Campo(4).Text = IIf(IsNull(D1!LimiteVenta), 0, D1!LimiteVenta)
       Campo(5).Text = IIf(IsNull(D1!LimiteTotal), 0, D1!LimiteTotal)
       For I = 0 To 5
           Campo(I).Text = Format(Campo(I).Text, "###,##0.00")
       Next I
    Else
       For I = 0 To 5
           Campo(I).Text = Format(0, "###,##0.00")
       Next I
    End If
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 6
    Campo(1).MaxLength = 6
    Campo(2).MaxLength = 6
    Campo(3).MaxLength = 12
    Campo(4).MaxLength = 12
    Campo(5).MaxLength = 12
    Screen.MousePointer = 0
End Sub
Private Sub Menu_Principal_Confirmar_Click()
    '----- Quito Colores
    For I = 0 To 5: Campo(0).BackColor = WHITE: Next I
    '----- Ejecuta Alta o Cambio
    If Siono("Están los Datos Correctos ? ") = True Then
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECotizacionDolares WHERE NoSucursal = " & NoSucursalGLOBAL
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          '----- Inserto Cotización del Dólar por Primera Vez
          Sql = "INSERT INTO SICAECotizacionDolares(NoSucursal, Fecha, Compra, LimiteCompra, Venta, LimiteVenta, LimiteTotal, Dolar, NoUsuario, NoAutorizoCambio, FechaUM, HoraUM) " & _
                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(StripString(Campo(0).Text)) & ", " & Val(StripString(Campo(3).Text)) & ", " & Val(StripString(Campo(1).Text)) & ", " & Val(StripString(Campo(4).Text)) & ", " & Val(StripString(Campo(5).Text)) & ", " & Val(StripString(Campo(2).Text)) & ", " & NoUsuarioGLOBAL & ", " & NoUsuarioGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       Else
          '----- Actualizo Cotización del Dólar
          Sql = "UPDATE SICAECotizacionDolares SET Compra = " & Val(StripString(Campo(0).Text)) & ", " & _
                                                  "Venta = " & Val(StripString(Campo(1).Text)) & ", " & _
                                                  "Dolar = " & Val(StripString(Campo(2).Text)) & ", " & _
                                                  "LimiteCompra = " & Val(StripString(Campo(3).Text)) & ", " & _
                                                  "LimiteVenta = " & Val(StripString(Campo(4).Text)) & ", " & _
                                                  "LimiteTotal = " & Val(StripString(Campo(5).Text)) & ", " & _
                                                  "NoAutorizoCambio = " & NoUsuarioGLOBAL & ", " & _
                                                  "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL
          SCONEXION.Execute (Sql)
          '----- Inserto Cambios de Cotización de Oro en Archivo Histórico
          Sql = "INSERT INTO SICAECotizacionDolaresCambios(NoSucursal, Fecha, Hora, Compra, LimiteCompra, Venta, LimiteVenta, LimiteTotal, Dolar, NoUsuario, NoAutorizoCambio, FechaUM, HoraUM) " & _
                "VALUES(" & NoSucursalGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', " & Val(StripString(Campo(0).Text)) & ", " & Val(StripString(Campo(3).Text)) & ", " & Val(StripString(Campo(1).Text)) & ", " & Val(StripString(Campo(4).Text)) & ", " & Val(StripString(Campo(5).Text)) & ", " & Val(StripString(Campo(2).Text)) & ", " & NoUsuarioGLOBAL & ", " & NoUsuarioGLOBAL & ")"
          SCONEXION.Execute (Sql)
       End If
    End If
    Unload Me
End Sub
Private Sub Menu_Principal_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
       Case Is = 1  '----- Confirmar
            Menu_Principal_Confirmar_Click
       Case Is = 2  '----- Salir
            Unload Me
    End Select
End Sub
