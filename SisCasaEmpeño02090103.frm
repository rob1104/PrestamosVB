VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MJUtileriasVentasRestauracionInventario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Utilerías: Ventas de Joyería: Restauración de Inventario"
   ClientHeight    =   2205
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7920
   Icon            =   "SisCasaEmpeño02090103.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2205
   ScaleWidth      =   7920
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1275
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   7815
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
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   7455
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   7515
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
         Left            =   1620
         TabIndex        =   3
         Top             =   300
         Width           =   6075
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Proceso:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   2055
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7920
      _ExtentX        =   13970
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
            Object.ToolTipText     =   "Restauración del Inventario"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   21
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   2760
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":4904
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":5AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090103.frx":5F0A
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
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MJUtileriasVentasRestauracionInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJUtileriasVentasRestauracionInventario
'   ARCHIVO     : SisCasaEmpeño02090103.frm
'   FUNCION     : OPCIONES: JOYERIA: UTILERIAS: VENTAS: RESTARUACION DE INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFolioSalida As Long
Dim Primero As Integer
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Restauración de Inventario de Ventas
                If Siono("Desea Continuar con este Proceso ?") = True Then
                   Screen.MousePointer = 11
                   '----- Elimino Inventario Real Anterior
                   SCONEXION.Execute ("DELETE FROM SICAEInventarioRealJoyeria")
                   '*******************************************************
                   '*                                                     *
                   '*     E N T R A D A S    A    I N V E N T A R I O     *
                   '*                                                     *
                   '*******************************************************
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAEInventarioJoyeriaEntradas ORDER BY AnioEntrada, FolioEntrada, Consecutivo"
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      '----- Obtengo Cantidad de Registros a Recorrer
                      D1.MoveLast
                      Registros = D1.RecordCount
                      D1.MoveFirst
                      Contador = 0
                      Avance.Cls
                      While Not D1.EOF
                            '----- Barra de Avance
                            Contador = Contador + 1
                            UpdateStatus NARANJA, "AFECTANDO ENTRADAS  ", Avance, Contador / Registros, True
                            '----- Afecto Entradas a Inventario de Joyería
                            If SiAfectaInventarioJoyeria(D1!NoCategoriaJoyeria) = "S" Then
                               AfectaInventarioJoyeria D1!NoSucursal, D1!NoCategoriaJoyeria, D1!NoClasificacion, D1!Cantidad, "+"
                            End If
                            '----- Siguiente Registro
                            D1.MoveNext
                      Wend
                   End If
                   '*******************************************************
                   '*                                                     *
                   '*     S A L I D A S    D E    I N V E N T A R I O     *
                   '*                                                     *
                   '*******************************************************
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAEInventarioJoyeriaSalidas WHERE Estatus = 'A' ORDER BY AnioSalida, FolioSalida, Consecutivo"
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      '----- Obtengo Cantidad de Registros a Recorrer
                      D1.MoveLast
                      Registros = D1.RecordCount
                      D1.MoveFirst
                      Contador = 0
                      Avance.Cls
                      While Not D1.EOF
                            '----- Barra de Avance
                            Contador = Contador + 1
                            UpdateStatus NARANJA, "AFECTANDO SALIDAS  ", Avance, Contador / Registros, True
                            '----- Afecto Salidas de Inventario de Joyería
                            If SiAfectaInventarioJoyeria(D1!NoCategoriaJoyeria) = "S" Then
                               AfectaInventarioJoyeria D1!NoSucursal, D1!NoCategoriaJoyeria, D1!NoClasificacion, D1!Cantidad, "-"
                            End If
                            '----- Siguiente Registro
                            D1.MoveNext
                      Wend
                   End If
                   Screen.MousePointer = 0
                   '----- Despliego Proceso Terminado
                   Mensaje "El Proceso de Restauración de Inventario terminó Exitosamente"
                   Avance.Cls
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Restauración de Inventario
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
