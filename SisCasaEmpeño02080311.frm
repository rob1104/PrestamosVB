VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBCatalogosCotizacionPlata 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Cotización de Plata"
   ClientHeight    =   3705
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   6600
   Icon            =   "SisCasaEmpeño02080311.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   6600
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   5
      Left            =   1320
      TabIndex        =   5
      Top             =   3240
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   4
      Left            =   1320
      TabIndex        =   4
      Top             =   2880
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   3
      Left            =   1320
      TabIndex        =   3
      Top             =   2520
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   2
      Left            =   1320
      TabIndex        =   2
      Top             =   2160
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   1320
      TabIndex        =   1
      Top             =   1800
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1320
      TabIndex        =   0
      Top             =   1440
      Width           =   1395
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   1588
      ButtonWidth     =   2963
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "      F6 Confirmar      "
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F9 Salir       "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   5040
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
            Picture         =   "SisCasaEmpeño02080311.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080311.frx":2EC6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label11 
      Caption         =   "Joyería 925:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   3300
      Width           =   1455
   End
   Begin VB.Label Label10 
      Caption         =   "Ley 999:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   12
      Top             =   2940
      Width           =   1455
   End
   Begin VB.Label Label9 
      Caption         =   "Ley 925:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   2580
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Ley 900:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   2220
      Width           =   1455
   End
   Begin VB.Label Label7 
      Caption         =   "Ley 720:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   1860
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Ley 500:"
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
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   1500
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "COTIZACION DE LA PLATA"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   1020
      Width           =   6375
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Division 
         Caption         =   "-"
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCatalogosCotizacionPlata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosCotizacionPlata
'   ARCHIVO     : SisCasaEmpeño02080311.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: COTIZACION DE PLATA
'   FECHA INICIO: 14-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim D1 As ADODB.Recordset
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 5
        Campo(I).Text = "0.00"
    Next I
End Sub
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
    Campo(Index).Text = Format(Campo(Index).Text, "$###,##0.00")
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Obtengo Datos de la Cotización de Plata
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionPlata WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Campo(0).Text = IIf(IsNull(D1!Ley500), 0, D1!Ley500)
       Campo(1).Text = IIf(IsNull(D1!Ley720), 0, D1!Ley720)
       Campo(2).Text = IIf(IsNull(D1!Ley900), 0, D1!Ley900)
       Campo(3).Text = IIf(IsNull(D1!Ley925), 0, D1!Ley925)
       Campo(4).Text = IIf(IsNull(D1!Ley999), 0, D1!Ley999)
       Campo(5).Text = IIf(IsNull(D1!Joyeria925), 0, D1!Joyeria925)
       Campo(0).Text = Format(Campo(0).Text, "$###,##0.00")
       Campo(1).Text = Format(Campo(1).Text, "$###,##0.00")
       Campo(2).Text = Format(Campo(2).Text, "$###,##0.00")
       Campo(3).Text = Format(Campo(3).Text, "$###,##0.00")
       Campo(4).Text = Format(Campo(4).Text, "$###,##0.00")
       Campo(5).Text = Format(Campo(5).Text, "$###,##0.00")
    Else
       Inicializa
    End If
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 12
    Campo(1).MaxLength = 12
    Campo(2).MaxLength = 12
    Campo(3).MaxLength = 12
    Campo(4).MaxLength = 12
    Campo(5).MaxLength = 12
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Establezco Controles
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    Campo(3).Enabled = False
    Campo(4).Enabled = False
    Campo(5).Enabled = False
    DoEvents
    Campo(0).BackColor = WHITE
    Campo(1).BackColor = WHITE
    Campo(2).BackColor = WHITE
    Campo(3).BackColor = WHITE
    Campo(4).BackColor = WHITE
    Campo(5).BackColor = WHITE
    DoEvents
    '----- Ejecuta Alta o Cambio
    If Siono("Están los Datos Correctos ? ") = True Then
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECotizacionPlata WHERE SysKey = 1"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          '----- Inserto Cotización de la PLATA por Primera Vez
          Sql = "INSERT INTO SICAECotizacionPlata(SysKey, Ley500, Ley720, Ley900, Ley925, Ley999, Joyeria925, NoUsuario, FechaUM)" & _
                "VALUES(1, " & Val(Format(Campo(0).Text, "0000000000.00")) & ", " & Val(Format(Campo(1).Text, "0000000000.00")) & ", " & _
                Val(Format(Campo(2).Text, "0000000000.00")) & ", " & Val(Format(Campo(3).Text, "0000000000.00")) & ", " & _
                Val(Format(Campo(4).Text, "0000000000.00")) & ", " & Val(Format(Campo(5).Text, "0000000000.00")) & ", " & _
                NoUsuarioGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
          SCONEXION.Execute (Sql)
       Else
          '----- Actualizo Cotización de la PLATA
          Sql = "UPDATE SICAECotizacionPlata SET Ley500 = " & Val(Format(Campo(0).Text, "0000000000.00")) & ", " & _
                                                "Ley720 = " & Val(Format(Campo(1).Text, "0000000000.00")) & ", " & _
                                                "Ley900 = " & Val(Format(Campo(2).Text, "0000000000.00")) & ", " & _
                                                "Ley925 = " & Val(Format(Campo(3).Text, "0000000000.00")) & ", " & _
                                                "Ley999 = " & Val(Format(Campo(4).Text, "0000000000.00")) & ", " & _
                                                "Joyeria925 = " & Val(Format(Campo(5).Text, "0000000000.00")) & ", " & _
                                                "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                "NoUsuario = " & NoUsuarioGLOBAL & " " & _
                                                "WHERE SysKey = 1"
          SCONEXION.Execute (Sql)
       End If
    End If
    Unload Me
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
