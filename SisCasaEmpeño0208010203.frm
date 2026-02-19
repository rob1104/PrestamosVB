VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasPlazosVerificar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Plazos: Verificar"
   ClientHeight    =   2190
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   6525
   Icon            =   "SisCasaEmpeño0208010203.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   6525
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1215
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   6435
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
         Left            =   180
         ScaleHeight     =   255
         ScaleWidth      =   6015
         TabIndex        =   4
         Top             =   720
         Width           =   6075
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
         Width           =   4635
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
      Width           =   6525
      _ExtentX        =   11509
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Verifica el Vencimiento de las Prorrogas"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2400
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
            Picture         =   "SisCasaEmpeño0208010203.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":4904
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010203.frx":4D56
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
Attribute VB_Name = "MBUtileriasPlazosVerificar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasPlazosVerificar
'   ARCHIVO     : SisCasaEmpeño0208010203.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PLAZOS: VERIFICAR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 18-OCT-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFechaVencimiento As String
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Quito Barra de Avance
    Avance.Visible = False
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico Vencimiento de Plazos
                If Siono("Desea Continuar con este Proceso ?") = True Then
                   Screen.MousePointer = 11
                   '----- Selecciono Todas los Plazos
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAEBoletasPlazos WHERE Estatus = 'A' " & _
                                                          "ORDER BY NoSucursal, FolioPlazo"
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      '----- Obtengo Cantidad de Registros a Recorrer
                      Avance.Cls
                      Avance.Visible = True
                      D1.MoveLast
                      Registros = D1.RecordCount
                      D1.MoveFirst
                      Contador = 0
                      '----- Recorro todos los registros seleccionados
                      While Not D1.EOF
                            '----- Barra de Avance
                            Contador = Contador + 1
                            UpdateStatus NARANJA, "VERIFICANDO PLAZOS    ", Avance, Contador / Registros, True
                            '----- Determini Fecha de Plazo
                            VFechaVencimiento = IIf(IsNull(D1!FechaPlazo), "", Mid(D1!FechaPlazo, 7, 2) + "/" + Mid(D1!FechaPlazo, 5, 2) + "/" + Mid(D1!FechaPlazo, 1, 4))
                            '----- Veriico Fecha de Vencimiento del Plazo
                            If CDate(VFechaVencimiento) > CDate(FechaSISTEMA) Then
                               Sql = "UPDATE SICAEBoletasPlazos SET Estatus = 'V', " & _
                                                                   "FechaVencida = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                   "HoraVencida = '" & DeterminaHoraServidor() & "' " & _
                                                                   "WHERE NoSucursal = " & D1!NoSucursal & " AND " & _
                                                                         "FolioPlazo = " & D1!FolioPlazo
                               SCONEXION.Execute (Sql)
                            End If
                            '----- Siguiente Registro
                            D1.MoveNext
                      Wend
                      Mensaje "Proceso de Verificación de Vencimientos de Plazos terminado Exitosamente"
                      Avance.Visible = False
                      Unload Me
                      Exit Sub
                   Else
                      Mensaje "NO hay Plazos Capturados"
                   End If
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Verificar Vencimiento de Plazos
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
