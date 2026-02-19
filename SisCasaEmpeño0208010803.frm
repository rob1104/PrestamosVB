VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasProcesosPerfilesUsuarios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Perfiles de Usuarios"
   ClientHeight    =   2205
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7095
   Icon            =   "SisCasaEmpeño0208010803.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2205
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1275
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   6975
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
         ScaleWidth      =   6615
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   6675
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
         Left            =   1620
         TabIndex        =   3
         Top             =   300
         Width           =   5235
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
      Width           =   7095
      _ExtentX        =   12515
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
            Object.ToolTipText     =   "Actualiza los Perfiles de Usuarios"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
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
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":4904
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010803.frx":5630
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
Attribute VB_Name = "MBUtileriasProcesosPerfilesUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosPerfilesUsuarios
'   ARCHIVO     : SisCasaEmpeño0208010803.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: PERFILES DE USUARIOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 18-NOV-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Actualizar los Perfiles de Usuario
                If Siono("Desea Actualizar los Perfiles de Usuarios ?") = True Then
                   '----- Despliego Mensaje
                   Mensaje "Despues de ejecutar este Proceso es muy IMPORTANTE que todos los Usuarios" & Salto & _
                           "se vuelvan a Firmar para reasignar de nuevo su perfil"
                   Screen.MousePointer = 11
                   '----- Elimino Opciones de Sistemas
                   SCONEXION.Execute ("DELETE FROM SICAECatalogoOpcionesSistemas")
                   '----- Creo Opciones de Nuevo
                   VerificaOpcionesSistemas
                   '----- Verifico Conceptos de PAGOS MULTIPLES ENTRADA
                   Set D3 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoConceptos WHERE NoConcepto = 50"
                   D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D3, "") = True Then
                      Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM)" & _
                            "VALUES(50, 'PAGOS MULTIPLES DE GASTOS GENERALES', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Verifico Conceptos de PAGOS MULTIPLES SALIDA
                   Set D3 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoConceptos WHERE NoConcepto = 51"
                   D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D3, "") = True Then
                      Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM)" & _
                            "VALUES(51, 'PAGOS MULTIPLES DE ENTRADAS A CAJA', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Verifico Conceptos de CANCELACION DE ABONITOS NO APLICADOS
                   Set D3 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoConceptos WHERE NoConcepto = 52"
                   D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D3, "") = True Then
                      Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM)" & _
                            "VALUES(52, 'CANCELACION DE ABONITOS NO APLICADOS', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Verifico Conceptos de CHEQUES DE LA FEDERACION
                   Set D3 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoConceptos WHERE NoConcepto = 100"
                   D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D3, "") = True Then
                      Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM)" & _
                            "VALUES(100, 'CHEQUES DE LA FEDERACION', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Recorro todos los Usuarios
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral ORDER BY NoUsuario"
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
                            UpdateStatus NARANJA, "CAMBIANDO PERFILES  ", Avance, Contador / Registros, True
                            '----- Elimino Opciones Anteriores
                            Sql = "DELETE FROM SICAECatalogoUsuariosDetalle WHERE NoUsuario = " & D1!NoUsuario
                            SCONEXION.Execute (Sql)
                            '----- Grabo Opciones del Perfil
                            Set D2 = New ADODB.Recordset
                            Sql = "SELECT Perfil" & Format(D1!Perfil, "00") & " AS SPerfil, * FROM SICAECatalogoOpcionesSistemas"
                            D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                            If Datavacio(D2, "") = False Then
                               While Not D2.EOF
                                     '----- Cargo Opciones de Tabla
                                     Sql = "INSERT INTO SICAECatalogoUsuariosDetalle(Sistema, NoUsuario, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                                           "VALUES(" & D2!Sistema & ", " & D1!NoUsuario & ", " & D2!Opcion & ", " & D2!SOpcion & ", " & D2!SSOpcion & ", " & D2!SSSOpcion & ", " & D2!SSSSOpcion & ", '" & D2!NombreOpcion & "', '" & IIf(D1!Perfil = 8, "S", D2!SPerfil) & "')"
                                     SCONEXION.Execute (Sql)
                                     '----- Siguiente Registro
                                     D2.MoveNext
                               Wend
                            End If
                            '----- Siguiente Registro
                            D1.MoveNext
                      Wend
                   End If
                   Screen.MousePointer = 0
                   '----- Despliego Proceso Terminado
                   Mensaje "El Proceso de Actualización de Perfiles de Usuarios terminó Exitosamente"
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
           Case Is = 1  '----- Actualización de Perfiles de Usuario
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
