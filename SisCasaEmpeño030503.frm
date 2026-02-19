VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBHerramientasArqueoDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - Configuración: Herramientas: Arqueo de Dólares"
   ClientHeight    =   4995
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8325
   Icon            =   "SisCasaEmpeño030503.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   8325
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FDenominacion 
      Height          =   2535
      Left            =   60
      TabIndex        =   14
      Top             =   2400
      Width           =   8235
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   7
         Left            =   5340
         TabIndex        =   7
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   5340
         TabIndex        =   6
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   5340
         TabIndex        =   5
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   1320
         TabIndex        =   4
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   3
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   2
         Top             =   600
         Width           =   915
      End
      Begin VB.Label LBillete 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   675
         Left            =   180
         TabIndex        =   29
         Top             =   1740
         Width           =   3735
      End
      Begin VB.Label LTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   675
         Left            =   4200
         TabIndex        =   28
         Top             =   1740
         Width           =   3735
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   5
         Left            =   6360
         TabIndex        =   27
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $1:"
         Height          =   195
         Index           =   5
         Left            =   4200
         TabIndex        =   26
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   4
         Left            =   6360
         TabIndex        =   25
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $5:"
         Height          =   195
         Index           =   4
         Left            =   4200
         TabIndex        =   24
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   3
         Left            =   6360
         TabIndex        =   23
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $10:"
         Height          =   195
         Index           =   3
         Left            =   4200
         TabIndex        =   22
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   2
         Left            =   2340
         TabIndex        =   21
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $20:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   20
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   1
         Left            =   2340
         TabIndex        =   19
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $50:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   18
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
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
         Index           =   0
         Left            =   2340
         TabIndex        =   17
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $100:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   16
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "DENOMINACION DE BILLETES"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   180
         TabIndex        =   15
         Top             =   180
         Width           =   7755
      End
   End
   Begin VB.Frame FFolio 
      Height          =   1515
      Left            =   60
      TabIndex        =   8
      Top             =   900
      Width           =   8235
      Begin SicaeMATAMOROS.AutoCompleteCombo Usuario 
         Height          =   315
         Left            =   1200
         TabIndex        =   0
         Top             =   660
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   1200
         TabIndex        =   1
         Top             =   1020
         Width           =   6855
      End
      Begin VB.Label Label5 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   1080
         Width           =   2115
      End
      Begin VB.Label LFechaPago 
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
         Left            =   1200
         TabIndex        =   12
         Top             =   300
         Width           =   6855
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   720
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Guardar Arqueo de Dólares"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   5220
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":4CE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030503.frx":58D6
            Key             =   ""
         EndProperty
      EndProperty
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
Attribute VB_Name = "MBHerramientasArqueoDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBHerramientasArqueoDolares
'   ARCHIVO     : SisCasaEmpeño030503.frm
'   FUNCION     : CONFIGURACION: HERRAMINETAS: ARQUEO DE DOLARES
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 19-ABR-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim VBillete As Double
Dim FolioSiguiente As Long
Private Sub Campo_Change(Index As Integer)
    Select Case Index
           Case Is = 2
                Denominacion(0) = Format(Val(Campo(2).Text) * 100, "$###,###,##0.00")
           Case Is = 3
                Denominacion(1) = Format(Val(Campo(3).Text) * 50, "$###,###,##0.00")
           Case Is = 4
                Denominacion(2) = Format(Val(Campo(4).Text) * 20, "$###,###,##0.00")
           Case Is = 5
                Denominacion(3) = Format(Val(Campo(5).Text) * 10, "$###,###,##0.00")
           Case Is = 6
                Denominacion(4) = Format(Val(Campo(6).Text) * 5, "$###,###,##0.00")
           Case Is = 7
                Denominacion(5) = Format(Val(Campo(7).Text) * 1, "$###,###,##0.00")
    End Select
    '----- Calculo Total
    CalculaTotales
End Sub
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
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(Usuario.Text) = "S" Then
       Mensaje "NO puede haber Arqueo de Dólares si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 8
    Campo(3).MaxLength = 8
    Campo(4).MaxLength = 8
    Campo(5).MaxLength = 8
    Campo(6).MaxLength = 8
    Campo(7).MaxLength = 8
    '----- Cargo Usuarios
    CargoUsuarios
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Recalculo Totales
                CalculaTotales
                '----- Valido Usuario
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & Usuario.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Usuario NO Existe"
                   Usuario.SetFocus
                   Exit Sub
                End If
                '----- Confirmar Arqueo de Dólares
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Obtengo Folio Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteCorteBilleteDLLS(NoSucursalGLOBAL)
                   '----- Grabo Arqueo de Dólares
                   Sql = "INSERT INTO SICAECortesBilleteDolares(NoSucursal, Folio, Fecha, Observacion, Importe, B100, B50, B20, B10, B5, B1, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Campo(1).Text & "', " & Val(StripString(LTotal.Caption)) & ", " & Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & _
                         Val(Campo(5).Text) & ", " & Val(Campo(6).Text) & ", " & Val(Campo(7).Text) & ", 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ')"
                   SCONEXION.Execute (Sql)
                   '----- Imprimo Ticket de Arqueo de Dólares
                   If ConTICKET = "SI" Then
                      ImprimeTicketArqueoDolares FolioSiguiente
                   End If
                   Usuario.SetFocus
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Usuario.SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
    '----- Limpio Campos
    Limpiar
    Usuario.SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Arqueo de Dólares
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Denominacion(0).Caption = "$0.00"
    Denominacion(1).Caption = "$0.00"
    Denominacion(2).Caption = "$0.00"
    Denominacion(3).Caption = "$0.00"
    Denominacion(4).Caption = "$0.00"
    Denominacion(5).Caption = "$0.00"
    Campo(1).Text = ""
    Campo(2).Text = "0"
    Campo(3).Text = "0"
    Campo(4).Text = "0"
    Campo(5).Text = "0"
    Campo(6).Text = "0"
    Campo(7).Text = "0"
    LTotal.Caption = "$0.00"
    LBillete.Caption = "0"
    Usuario.Text = UsuarioGLOBAL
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
       Usuario.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Usuario.ListIndex = 0
    End If
End Sub
Private Sub CalculaTotales()
    '----- Calculo Totales de Denominación
    VTotal = 0: VBillete = 0
    '----- Sumo Importe en Pesos
    For I = 0 To 5
        VTotal = VTotal + Val(StripString(Denominacion(I).Caption))
    Next I
    '----- Sumo Cantidad de Billetes
    For I = 2 To 7
        VBillete = VBillete + Val(Campo(I).Text)
    Next I
    '----- Despliego Valores
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    LBillete.Caption = Format(VBillete, "###,##0")
End Sub
Private Sub ImprimeTicketArqueoDolares(F As Long)
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + "===================="
    Printer.Print " " + AjustaCentro("A R Q U E O   D E", 20)
    Printer.Print " " + AjustaCentro("D O L A R E S", 20)
    Printer.Print " " + "===================="
    Printer.FontSize = 5: Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " "
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " USUARIO: " + Usuario.Text
    Printer.Print " IMPORTE: " + Format(Val(StripString(LTotal.Caption)), "$###,###,##0.00")
    If Vacio(Campo(1).Text) = "N" Then
       Printer.Print " OBSERVACION: "
       Printer.Print " " + Mid(Campo(1).Text, 1, 30)
       If Vacio(Mid(Campo(1).Text, 31, 30)) = "N" Then
          Printer.Print " " + Mid(Campo(1).Text, 31, 30)
       End If
    End If
    Printer.Print " "
    Printer.Print "DENOMINACION BILLETES/MONEDAS "
    Printer.Print " ----- ------- -------------"
    If Val(Campo(2).Text) <> 0 Then
       Printer.Print " B$100 " + AjustaDer(Format(Campo(2).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(0).Caption, 13)
    End If
    If Val(Campo(3).Text) <> 0 Then
       Printer.Print " B $50 " + AjustaDer(Format(Campo(3).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(1).Caption, 13)
    End If
    If Val(Campo(4).Text) <> 0 Then
       Printer.Print " B $20 " + AjustaDer(Format(Campo(4).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(2).Caption, 13)
    End If
    If Val(Campo(5).Text) <> 0 Then
       Printer.Print " B $10 " + AjustaDer(Format(Campo(5).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(3).Caption, 13)
    End If
    If Val(Campo(6).Text) <> 0 Then
       Printer.Print " B  $5 " + AjustaDer(Format(Campo(6).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(4).Caption, 13)
    End If
    If Val(Campo(7).Text) <> 0 Then
       Printer.Print " B  $1 " + AjustaDer(Format(Campo(7).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(5).Caption, 13)
    End If
    Printer.Print " ----- ------- -------------"
    Printer.Print " TOTAL " + AjustaDer(Format(VBillete, "###,##0"), 7) + " " + AjustaDer(LTotal.Caption, 13)
    Printer.Print " "
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + "  " + Format(DeterminaHoraServidor(), "hh:mm ampm")
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
End Sub
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub

