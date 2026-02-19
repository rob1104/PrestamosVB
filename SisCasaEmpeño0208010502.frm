VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCorreccionesUsuariosDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Correcciones: Usuarios de Dólares"
   ClientHeight    =   4350
   ClientLeft      =   2580
   ClientTop       =   1200
   ClientWidth     =   8250
   Icon            =   "SisCasaEmpeño0208010502.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4350
   ScaleWidth      =   8250
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBoleta 
      Height          =   2655
      Left            =   60
      TabIndex        =   5
      Top             =   1680
      Width           =   8175
      Begin VB.ComboBox NuevoUsuario 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   1980
         Width           =   6315
      End
      Begin VB.Label Label3 
         Caption         =   "Nuevo Usuario:"
         Height          =   195
         Left            =   300
         TabIndex        =   20
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   120
         Top             =   1800
         Width           =   7935
      End
      Begin VB.Label LCaja 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5400
         TabIndex        =   18
         Top             =   660
         Width           =   495
      End
      Begin VB.Label LTipoCambioPromedio 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   7200
         TabIndex        =   16
         Top             =   660
         Width           =   855
      End
      Begin VB.Label LUsuario 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1500
         TabIndex        =   11
         Top             =   300
         Width           =   3075
      End
      Begin VB.Label LTipoMovimiento 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1500
         TabIndex        =   10
         Top             =   660
         Width           =   3075
      End
      Begin VB.Label LCantidadPesos 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1500
         TabIndex        =   8
         Top             =   1380
         Width           =   2415
      End
      Begin VB.Label LCantidadDolares 
         Alignment       =   2  'Center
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1500
         TabIndex        =   7
         Top             =   1020
         Width           =   2415
      End
      Begin VB.Label LFecha 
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5400
         TabIndex        =   6
         Top             =   300
         Width           =   2655
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario Actual:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo Movimiento:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Cantidad Pesos:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   9
         Top             =   1440
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Cantidad Dólares:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   14
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   4740
         TabIndex        =   15
         Top             =   360
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Cambio:"
         Height          =   195
         Index           =   3
         Left            =   6000
         TabIndex        =   17
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label9 
         Caption         =   "Caja:"
         Height          =   195
         Index           =   6
         Left            =   4740
         TabIndex        =   19
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8175
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   2520
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Movimiento de Dólares:"
         Height          =   195
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2835
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   4620
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   18
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":5D0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":697C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":6C96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":6FB0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":72CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":75E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":7A36
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010502.frx":8310
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Corrección de Usuarios de Movimientos de Dólares"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F7 Limpiar Datos  "
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F9 Salir       "
            Object.Tag             =   "Salir"
            ImageIndex      =   18
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasCorreccionesUsuariosDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCorreccionesUsuariosDolares
'   ARCHIVO     : SisCasaEmpeño0208010502.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CORRECCIONES: USUARIOS DE DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VUsuario As Integer
Private Sub Campo_GotFocus(Index As Integer)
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido que exista el Folio de Dólares
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Folio de Dólares NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego Valores del Folio de Dólares
             LUsuario.Caption = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
             LFecha.Caption = IIf(IsNull(D1!Fecha), "", Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy"))
             LTipoMovimiento.Caption = IIf(IsNull(D1!TipoMovimiento), "", IIf(D1!TipoMovimiento = 1, "COMPRA", "VENTA"))
             LCantidadDolares.Caption = IIf(IsNull(D1!CantidadDolares), "$0.00", Format(D1!CantidadDolares, "$##,###,##0.00"))
             LCantidadPesos.Caption = IIf(IsNull(D1!CantidadPesos), "$0.00", Format(D1!CantidadPesos, "$##,###,##0.00"))
             LCaja.Caption = IIf(IsNull(D1!Caja), 0, D1!Caja)
             LTipoCambioPromedio.Caption = IIf(IsNull(D1!TipoCambioPromedio), "$0.00", Format(D1!TipoCambioPromedio, "$##,###,##0.00"))
             VUsuario = IIf(IsNull(D1!NoUsuario), 0, D1!NoUsuario)
             '----- Establezco Controles
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
             NuevoUsuario.Enabled = True
             NuevoUsuario.SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(NuevoUsuario.Text) = "S" Then
       Mensaje "NO puede haber Cambios de Usuarios si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Paramétros de Campos
    Campo(0).MaxLength = 10
    '----- Cargo Usuarios
    CargoUsuarios
End Sub
Private Sub NuevoUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub NuevoUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no sea el mismo Usuario
                If VUsuario = DameNumeroUsuario(NuevoUsuario.Text) Then
                   MensajeError "El Nuevo Usuario es el mismo que el Usuario Actual"
                   NuevoUsuario.SetFocus
                   Exit Sub
                End If
                '----- Confirmar Corrección de Usuario
                If Siono("Desea Confirmar este Cambio ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cambio el Usuario en Dólares
                   Sql = "UPDATE SICAEDolares SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Folio = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Despliego Mensaje de Final
                   Mensaje "Corrección de Usuario realizado con Exito"
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Correcciones de Usuarios de Dólares
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Datos
    LUsuario.Caption = ""
    LFecha.Caption = ""
    LTipoMovimiento.Caption = ""
    LCantidadDolares.Caption = ""
    LCantidadPesos.Caption = ""
    LCaja.Caption = ""
    LTipoCambioPromedio.Caption = ""
    Campo(0).Enabled = True
    Campo(0).Text = ""
    NuevoUsuario.Enabled = False
    If Vacio(NuevoUsuario.Text) = "N" Then NuevoUsuario.ListIndex = 0
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       NuevoUsuario.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             NuevoUsuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       NuevoUsuario.ListIndex = 0
    End If
End Sub

