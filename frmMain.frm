VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmMain 
   Caption         =   "Erf Builder v.01"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4530
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   4530
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   9
      Left            =   1320
      TabIndex        =   34
      Top             =   3600
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   8
      Left            =   1320
      TabIndex        =   33
      Top             =   3240
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   7
      Left            =   1320
      TabIndex        =   32
      Top             =   2880
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   6
      Left            =   1320
      TabIndex        =   31
      Top             =   2520
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   5
      Left            =   1320
      TabIndex        =   30
      Top             =   2160
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   4
      Left            =   1320
      TabIndex        =   29
      Top             =   1800
      Width           =   975
   End
   Begin VB.CommandButton cmdMesh8 
      Caption         =   "Mesh 8"
      Height          =   315
      Left            =   240
      TabIndex        =   28
      Top             =   3240
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh9 
      Caption         =   "Mesh 9"
      Height          =   315
      Left            =   240
      TabIndex        =   27
      Top             =   3600
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh4 
      Caption         =   "Mesh 4"
      Height          =   315
      Left            =   240
      TabIndex        =   26
      Top             =   1800
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh5 
      Caption         =   "Mesh 5"
      Height          =   315
      Left            =   240
      TabIndex        =   25
      Top             =   2160
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh6 
      Caption         =   "Mesh 6"
      Height          =   315
      Left            =   240
      TabIndex        =   24
      Top             =   2520
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh7 
      Caption         =   "Mesh 7"
      Height          =   315
      Left            =   240
      TabIndex        =   23
      Top             =   2880
      Width           =   915
   End
   Begin VB.TextBox txtRadius 
      Height          =   285
      Left            =   3360
      TabIndex        =   21
      Text            =   "30"
      Top             =   1920
      Width           =   975
   End
   Begin VB.TextBox txtPz 
      Height          =   285
      Left            =   3360
      TabIndex        =   17
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtPy 
      Height          =   285
      Left            =   3360
      TabIndex        =   16
      Text            =   "0"
      Top             =   1200
      Width           =   975
   End
   Begin VB.TextBox txtPx 
      Height          =   285
      Left            =   3360
      TabIndex        =   15
      Text            =   "0"
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtlode 
      Height          =   285
      Left            =   3360
      TabIndex        =   12
      Text            =   "32000000"
      Top             =   480
      Width           =   975
   End
   Begin VB.TextBox txtLodb 
      Height          =   285
      Left            =   3360
      TabIndex        =   11
      Text            =   "0"
      Top             =   120
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   3
      Left            =   1320
      TabIndex        =   9
      Top             =   1440
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   2
      Left            =   1320
      TabIndex        =   8
      Top             =   1080
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   7
      Top             =   720
      Width           =   975
   End
   Begin VB.TextBox uvname 
      Height          =   285
      Index           =   0
      Left            =   1320
      TabIndex        =   6
      Top             =   360
      Width           =   975
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "Update"
      Height          =   315
      Left            =   2400
      TabIndex        =   5
      Top             =   2340
      Width           =   915
   End
   Begin VB.CommandButton cmdBuild 
      Caption         =   "Build"
      Height          =   315
      Left            =   3360
      TabIndex        =   4
      Top             =   2340
      Width           =   1035
   End
   Begin VB.CommandButton cmdMesh3 
      Caption         =   "Mesh 3"
      Height          =   315
      Left            =   240
      TabIndex        =   3
      Top             =   1440
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh2 
      Caption         =   "Mesh 2"
      Height          =   315
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh1 
      Caption         =   "Mesh 1"
      Height          =   315
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   915
   End
   Begin VB.CommandButton cmdMesh0 
      Caption         =   "Mesh 0"
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   915
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   -180
      Top             =   -180
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lbl2 
      Caption         =   "Radius"
      Height          =   195
      Left            =   2460
      TabIndex        =   22
      Top             =   1980
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Parent Z"
      Height          =   255
      Left            =   2460
      TabIndex        =   20
      Top             =   1620
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Parent Y"
      Height          =   255
      Left            =   2460
      TabIndex        =   19
      Top             =   1260
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Parent X"
      Height          =   255
      Left            =   2460
      TabIndex        =   18
      Top             =   900
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Lod End"
      Height          =   255
      Left            =   2460
      TabIndex        =   14
      Top             =   480
      Width           =   915
   End
   Begin VB.Label Label2 
      Caption         =   "Lod Begin"
      Height          =   255
      Left            =   2460
      TabIndex        =   13
      Top             =   120
      Width           =   915
   End
   Begin VB.Label Label1 
      Caption         =   "Texture"
      Height          =   255
      Left            =   1440
      TabIndex        =   10
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim M0 As Integer
Dim mesh0_Filename As String
Dim M1 As Integer
Dim mesh1_Filename As String
Dim M2 As Integer
Dim mesh2_Filename As String
Dim M3 As Integer
Dim mesh3_Filename As String
Dim M4 As Integer
Dim mesh4_Filename As String
Dim M5 As Integer
Dim mesh5_Filename As String
Dim M6 As Integer
Dim mesh6_Filename As String
Dim M7 As Integer
Dim mesh7_Filename As String
Dim M8 As Integer
Dim mesh8_Filename As String
Dim M9 As Integer
Dim mesh9_Filename As String


Dim TF As Integer
Dim T_Filename As String
Dim MeshCount As Integer
Dim Mesh() As mMesh
Dim g_DX As New DirectX8
Dim g_D3DX As New D3DX8
Dim ErfHeader As mERFFILEHEADER
Dim LodBlock As mLOD_BLOCK



Public Sub process_mesh0()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX






PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M0) Then GoTo Finish
Get #M0, pPos, PhraseHolder
pPos = pPos + 1
Loop

pPos = pPos + 21
Get M0, pPos, lenName
ReDim Mesh(0)
Mesh(0).name = Space(lenName)

pPos = pPos + 2
Get M0, pPos, Mesh(0).name

pPos = pPos + lenName + 96

Get M0, pPos, numvert
pPos = pPos + 4


ReDim Mesh(0).vertices(numvert)

Mesh(0).beginmesh = 102
Mesh(0).numvert = numvert
For J = 0 To numvert - 1
    Get M0, pPos, Mesh(0).vertices(J)
    pPos = pPos + 12
Next J

Get M0, pPos, numUv
pPos = pPos + 4
ReDim Mesh(0).uv(numUv)
Mesh(0).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M0, pPos, Mesh(0).uv(J)
    Debug.Print Mesh(0).uv(J).U
    Debug.Print Mesh(0).uv(J).V
    pPos = pPos + 8
Next J

Get M0, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(0).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M0, pPos, Mesh(0).Faces(J)
    pPos = pPos + 29
Next J

Close #M0

D3DXMatrixIdentity matOut

For R = 0 To UBound(Mesh(0).vertices) - 1
Mesh(0).vertices(R).x = (Mesh(0).vertices(R).x * matOut.m11) + (Mesh(0).vertices(R).y * matOut.m21) + (Mesh(0).vertices(R).z * matOut.m31) + matOut.m41
Mesh(0).vertices(R).y = (Mesh(0).vertices(R).x * matOut.m12) + (Mesh(0).vertices(R).y * matOut.m22) + (Mesh(0).vertices(R).z * matOut.m32) + matOut.m42
Mesh(0).vertices(R).z = (Mesh(0).vertices(R).x * matOut.m13) + (Mesh(0).vertices(R).y * matOut.m23) + (Mesh(0).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(0).FaceNormals(numFaces)
ReDim Preserve Mesh(0).PlanePoints(numFaces)
Mesh(0).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(0).FaceNormals) - 1
Vector1.x = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).x
Vector1.y = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).y
Vector1.z = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).z
Vector2.x = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).x
Vector2.y = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).y
Vector2.z = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).z
Vector3.x = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).x
Vector3.y = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).y
Vector3.z = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(0).FaceNormals(R).x = vOutput.x
Mesh(0).FaceNormals(R).y = vOutput.y
Mesh(0).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(0).PlanePoints) - 1
pVector1.x = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).x
pVector1.y = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).y
pVector1.z = Mesh(0).vertices(Mesh(0).Faces(R).p1.face).z
pVector2.x = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).x
pVector2.y = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).y
pVector2.z = Mesh(0).vertices(Mesh(0).Faces(R).p2.face).z
pVector3.x = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).x
pVector3.y = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).y
pVector3.z = Mesh(0).vertices(Mesh(0).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(0).PlanePoints(R), pVector1, pVector2, pVector3
Next R

ReDim Preserve Mesh(0).vNormals(UBound(Mesh(0).vertices))
Mesh(0).PointNormalCount = UBound(Mesh(0).vertices)
For R = 0 To UBound(Mesh(0).vertices) - 1
D3DXVec3Normalize Mesh(0).vNormals(R), Mesh(0).vertices(R)
Next R


Mesh(0).ModelSurfaceRef = 319745
Mesh(0).Unknown3c = 12
Mesh(0).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(0).TextureNameLength = 6
Mesh(0).TextureName = uvname(0)
Mesh(0).End_Mesh = 0
Mesh(0).blank = 0
Mesh(0).dataLength = UBound(Mesh(0).Faces) * 3
Mesh(0).polyspacer = 0


ReDim Preserve Mesh(0).PolyIndex(UBound(Mesh(0).Faces))
For J = 0 To UBound(Mesh(0).Faces) - 1
Mesh(0).PolyIndex(J).point1 = Mesh(0).Faces(J).p1.face
Mesh(0).PolyIndex(J).point2 = Mesh(0).Faces(J).p2.face
Mesh(0).PolyIndex(J).point3 = Mesh(0).Faces(J).p3.face
Next J


Finish:
End Sub
Public Sub process_mesh1()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX


PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M1) Then GoTo Finish
Get #M1, pPos, PhraseHolder
pPos = pPos + 1
Loop

pPos = pPos + 21
Get M1, pPos, lenName
ReDim Preserve Mesh(1)
Mesh(1).name = Space(lenName)

pPos = pPos + 2
Get M1, pPos, Mesh(1).name

pPos = pPos + lenName + 96

Get M1, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(1).vertices(numvert)
Mesh(1).beginmesh = 102
Mesh(1).numvert = numvert
For J = 0 To numvert - 1
    Get M1, pPos, Mesh(1).vertices(J)
    pPos = pPos + 12
Next J

Get M1, pPos, numUv
pPos = pPos + 4
ReDim Mesh(1).uv(numUv)
Mesh(1).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M1, pPos, Mesh(1).uv(J)
    pPos = pPos + 8
Next J

Get M1, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(1).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M1, pPos, Mesh(1).Faces(J)
    pPos = pPos + 29
Next J

Close #M1



D3DXMatrixIdentity matOut

For R = 0 To UBound(Mesh(1).vertices) - 1
Mesh(1).vertices(R).x = (Mesh(1).vertices(R).x * matOut.m11) + (Mesh(1).vertices(R).y * matOut.m21) + (Mesh(1).vertices(R).z * matOut.m31) + matOut.m41
Mesh(1).vertices(R).y = (Mesh(1).vertices(R).x * matOut.m12) + (Mesh(1).vertices(R).y * matOut.m22) + (Mesh(1).vertices(R).z * matOut.m32) + matOut.m42
Mesh(1).vertices(R).z = (Mesh(1).vertices(R).x * matOut.m13) + (Mesh(1).vertices(R).y * matOut.m23) + (Mesh(1).vertices(R).z * matOut.m33) + matOut.m43
Next R

ReDim Preserve Mesh(1).FaceNormals(numFaces)
ReDim Preserve Mesh(1).PlanePoints(numFaces)
Mesh(1).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(1).FaceNormals) - 1
Vector1.x = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).x
Vector1.y = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).y
Vector1.z = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).z
Vector2.x = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).x
Vector2.y = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).y
Vector2.z = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).z
Vector3.x = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).x
Vector3.y = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).y
Vector3.z = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(1).FaceNormals(R).x = vOutput.x
Mesh(1).FaceNormals(R).y = vOutput.y
Mesh(1).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(1).PlanePoints) - 1
pVector1.x = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).x
pVector1.y = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).y
pVector1.z = Mesh(1).vertices(Mesh(1).Faces(R).p1.face).z
pVector2.x = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).x
pVector2.y = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).y
pVector2.z = Mesh(1).vertices(Mesh(1).Faces(R).p2.face).z
pVector3.x = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).x
pVector3.y = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).y
pVector3.z = Mesh(1).vertices(Mesh(1).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(1).PlanePoints(R), pVector1, pVector2, pVector3
Next R


ReDim Preserve Mesh(1).vNormals(UBound(Mesh(1).vertices))
Mesh(1).PointNormalCount = UBound(Mesh(1).vertices)
For R = 0 To UBound(Mesh(1).vertices) - 1
D3DXVec3Normalize Mesh(1).vNormals(R), Mesh(1).vertices(R)
Next R

Mesh(1).ModelSurfaceRef = 319745
Mesh(1).Unknown3c = 12
Mesh(1).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(1).TextureNameLength = 6
Mesh(1).TextureName = uvname(1)
Mesh(1).End_Mesh = 0
Mesh(1).blank = 0
Mesh(1).dataLength = UBound(Mesh(1).Faces) * 3
Mesh(1).polyspacer = 0

ReDim Preserve Mesh(1).PolyIndex(UBound(Mesh(1).Faces))
For J = 0 To UBound(Mesh(1).Faces) - 1
Mesh(1).PolyIndex(J).point1 = Mesh(1).Faces(J).p1.face
Mesh(1).PolyIndex(J).point2 = Mesh(1).Faces(J).p2.face
Mesh(1).PolyIndex(J).point3 = Mesh(1).Faces(J).p3.face
Next J

Finish:
End Sub
Public Sub process_mesh2()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M2) Then GoTo Finish
Get #M2, pPos, PhraseHolder
pPos = pPos + 1
Loop

pPos = pPos + 21
Get M2, pPos, lenName

ReDim Preserve Mesh(2)
Mesh(2).name = Space(lenName)

pPos = pPos + 2
Get M2, pPos, Mesh(2).name

pPos = pPos + lenName + 96


Get M2, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(2).vertices(numvert)
Mesh(2).beginmesh = 102
Mesh(2).numvert = numvert
For J = 0 To numvert - 1
    Get M2, pPos, Mesh(2).vertices(J)
    pPos = pPos + 12
Next J

Get M2, pPos, numUv
pPos = pPos + 4
ReDim Mesh(2).uv(numUv)
Mesh(2).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M2, pPos, Mesh(2).uv(J)
    pPos = pPos + 8
Next J

Get M2, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(2).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M2, pPos, Mesh(2).Faces(J)
    pPos = pPos + 29
Next J

Close #M2

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(2).vertices) - 1
Mesh(2).vertices(R).x = (Mesh(2).vertices(R).x * matOut.m11) + (Mesh(2).vertices(R).y * matOut.m21) + (Mesh(2).vertices(R).z * matOut.m31) + matOut.m41
Mesh(2).vertices(R).y = (Mesh(2).vertices(R).x * matOut.m12) + (Mesh(2).vertices(R).y * matOut.m22) + (Mesh(2).vertices(R).z * matOut.m32) + matOut.m42
Mesh(2).vertices(R).z = (Mesh(2).vertices(R).x * matOut.m13) + (Mesh(2).vertices(R).y * matOut.m23) + (Mesh(2).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(2).FaceNormals(numFaces)
ReDim Preserve Mesh(2).PlanePoints(numFaces)

Mesh(2).PolyNormalCount = numFaces
For R = 0 To UBound(Mesh(2).FaceNormals) - 1
Vector1.x = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).x
Vector1.y = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).y
Vector1.z = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).z
Vector2.x = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).x
Vector2.y = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).y
Vector2.z = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).z
Vector3.x = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).x
Vector3.y = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).y
Vector3.z = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(2).FaceNormals(R).x = vOutput.x
Mesh(2).FaceNormals(R).y = vOutput.y
Mesh(2).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(2).PlanePoints) - 1
pVector1.x = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).x
pVector1.y = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).y
pVector1.z = Mesh(2).vertices(Mesh(2).Faces(R).p1.face).z
pVector2.x = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).x
pVector2.y = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).y
pVector2.z = Mesh(2).vertices(Mesh(2).Faces(R).p2.face).z
pVector3.x = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).x
pVector3.y = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).y
pVector3.z = Mesh(2).vertices(Mesh(2).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(2).PlanePoints(R), pVector1, pVector2, pVector3
Next R

ReDim Preserve Mesh(2).vNormals(UBound(Mesh(2).vertices))
Mesh(2).PointNormalCount = UBound(Mesh(2).vertices)
For R = 0 To UBound(Mesh(2).vertices) - 1
D3DXVec3Normalize Mesh(2).vNormals(R), Mesh(2).vertices(R)
Next R

Mesh(2).ModelSurfaceRef = 319745
Mesh(2).Unknown3c = 12
Mesh(2).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(2).TextureNameLength = 6
Mesh(2).TextureName = uvname(2)
Mesh(2).End_Mesh = 0
Mesh(2).blank = 0
Mesh(2).dataLength = UBound(Mesh(2).Faces) * 3
Mesh(2).polyspacer = 0

'fill face points
ReDim Preserve Mesh(2).PolyIndex(UBound(Mesh(2).Faces))
For J = 0 To UBound(Mesh(2).Faces) - 1
Mesh(2).PolyIndex(J).point1 = Mesh(2).Faces(J).p1.face
Mesh(2).PolyIndex(J).point2 = Mesh(2).Faces(J).p2.face
Mesh(2).PolyIndex(J).point3 = Mesh(2).Faces(J).p3.face
Next J

Finish:
End Sub
Public Sub process_mesh3()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M3) Then GoTo Finish
Get #M3, pPos, PhraseHolder
pPos = pPos + 1
Loop

pPos = pPos + 21
Get M3, pPos, lenName

ReDim Preserve Mesh(3)
Mesh(3).name = Space(lenName)

pPos = pPos + 2
Get M3, pPos, Mesh(3).name

pPos = pPos + lenName + 96


Get M3, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(3).vertices(numvert)
Mesh(3).beginmesh = 102
Mesh(3).numvert = numvert
For J = 0 To numvert - 1
    Get M3, pPos, Mesh(3).vertices(J)
    pPos = pPos + 12
Next J

Get M3, pPos, numUv
pPos = pPos + 4
ReDim Mesh(3).uv(numUv)
Mesh(3).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M3, pPos, Mesh(3).uv(J)
    pPos = pPos + 8
Next J

Get M3, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(3).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M3, pPos, Mesh(3).Faces(J)
    pPos = pPos + 29
Next J

Close #M3

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(3).vertices) - 1
Mesh(3).vertices(R).x = (Mesh(3).vertices(R).x * matOut.m11) + (Mesh(3).vertices(R).y * matOut.m21) + (Mesh(3).vertices(R).z * matOut.m31) + matOut.m41
Mesh(3).vertices(R).y = (Mesh(3).vertices(R).x * matOut.m12) + (Mesh(3).vertices(R).y * matOut.m22) + (Mesh(3).vertices(R).z * matOut.m32) + matOut.m42
Mesh(3).vertices(R).z = (Mesh(3).vertices(R).x * matOut.m13) + (Mesh(3).vertices(R).y * matOut.m23) + (Mesh(3).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(3).FaceNormals(numFaces)
ReDim Preserve Mesh(3).PlanePoints(numFaces)
Mesh(3).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(3).FaceNormals) - 1
Vector1.x = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).x
Vector1.y = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).y
Vector1.z = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).z
Vector2.x = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).x
Vector2.y = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).y
Vector2.z = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).z
Vector3.x = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).x
Vector3.y = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).y
Vector3.z = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(3).FaceNormals(R).x = vOutput.x
Mesh(3).FaceNormals(R).y = vOutput.y
Mesh(3).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(3).PlanePoints) - 1
pVector1.x = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).x
pVector1.y = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).y
pVector1.z = Mesh(3).vertices(Mesh(3).Faces(R).p1.face).z
pVector2.x = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).x
pVector2.y = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).y
pVector2.z = Mesh(3).vertices(Mesh(3).Faces(R).p2.face).z
pVector3.x = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).x
pVector3.y = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).y
pVector3.z = Mesh(3).vertices(Mesh(3).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(3).PlanePoints(R), pVector1, pVector2, pVector3
Next R

ReDim Preserve Mesh(3).vNormals(UBound(Mesh(3).vertices))
Mesh(3).PointNormalCount = UBound(Mesh(3).vertices)
For R = 0 To UBound(Mesh(3).vertices) - 1
D3DXVec3Normalize Mesh(3).vNormals(R), Mesh(3).vertices(R)
Next R

Mesh(3).ModelSurfaceRef = 319745
Mesh(3).Unknown3c = 12
Mesh(3).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(3).TextureNameLength = 6
Mesh(3).TextureName = uvname(3)
Mesh(3).End_Mesh = 0
Mesh(3).blank = 0
Mesh(3).dataLength = UBound(Mesh(3).Faces) * 3
Mesh(3).polyspacer = 0


ReDim Preserve Mesh(3).PolyIndex(UBound(Mesh(3).Faces))
For J = 0 To UBound(Mesh(3).Faces) - 1
Mesh(3).PolyIndex(J).point1 = Mesh(3).Faces(J).p1.face
Mesh(3).PolyIndex(J).point2 = Mesh(3).Faces(J).p2.face
Mesh(3).PolyIndex(J).point3 = Mesh(3).Faces(J).p3.face
Next J



Finish:
End Sub

Public Sub process_mesh4()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M4) Then GoTo Finish
Get #M4, pPos, PhraseHolder
pPos = pPos + 1
Loop

pPos = pPos + 21
Get M4, pPos, lenName

ReDim Preserve Mesh(4)
Mesh(4).name = Space(lenName)

pPos = pPos + 2
Get M4, pPos, Mesh(4).name

pPos = pPos + lenName + 96


Get M4, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(4).vertices(numvert)
Mesh(4).beginmesh = 102
Mesh(4).numvert = numvert
For J = 0 To numvert - 1
    Get M4, pPos, Mesh(4).vertices(J)
    pPos = pPos + 12
Next J

Get M4, pPos, numUv
pPos = pPos + 4
ReDim Mesh(4).uv(numUv)
Mesh(4).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M4, pPos, Mesh(4).uv(J)
    pPos = pPos + 8
Next J

Get M4, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(4).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M4, pPos, Mesh(4).Faces(J)
    pPos = pPos + 29
Next J

Close #M4

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(4).vertices) - 1
Mesh(4).vertices(R).x = (Mesh(4).vertices(R).x * matOut.m11) + (Mesh(4).vertices(R).y * matOut.m21) + (Mesh(4).vertices(R).z * matOut.m31) + matOut.m41
Mesh(4).vertices(R).y = (Mesh(4).vertices(R).x * matOut.m12) + (Mesh(4).vertices(R).y * matOut.m22) + (Mesh(4).vertices(R).z * matOut.m32) + matOut.m42
Mesh(4).vertices(R).z = (Mesh(4).vertices(R).x * matOut.m13) + (Mesh(4).vertices(R).y * matOut.m23) + (Mesh(4).vertices(R).z * matOut.m33) + matOut.m43

Next R


ReDim Preserve Mesh(4).FaceNormals(numFaces)
ReDim Preserve Mesh(4).PlanePoints(numFaces)
Mesh(4).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(4).FaceNormals) - 1
Vector1.x = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).x
Vector1.y = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).y
Vector1.z = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).z
Vector2.x = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).x
Vector2.y = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).y
Vector2.z = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).z
Vector3.x = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).x
Vector3.y = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).y
Vector3.z = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(4).FaceNormals(R).x = vOutput.x
Mesh(4).FaceNormals(R).y = vOutput.y
Mesh(4).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(4).PlanePoints) - 1
pVector1.x = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).x
pVector1.y = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).y
pVector1.z = Mesh(4).vertices(Mesh(4).Faces(R).p1.face).z
pVector2.x = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).x
pVector2.y = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).y
pVector2.z = Mesh(4).vertices(Mesh(4).Faces(R).p2.face).z
pVector3.x = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).x
pVector3.y = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).y
pVector3.z = Mesh(4).vertices(Mesh(4).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(4).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(4).vNormals(UBound(Mesh(4).vertices))
Mesh(4).PointNormalCount = UBound(Mesh(4).vertices)
For R = 0 To UBound(Mesh(4).vertices) - 1
D3DXVec3Normalize Mesh(4).vNormals(R), Mesh(4).vertices(R)
Next R

Mesh(4).ModelSurfaceRef = 319745
Mesh(4).Unknown3c = 12
Mesh(4).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(4).TextureNameLength = 6
Mesh(4).TextureName = uvname(3)
Mesh(4).End_Mesh = 0
Mesh(4).blank = 0
Mesh(4).dataLength = UBound(Mesh(4).Faces) * 3
Mesh(4).polyspacer = 0

'fill face points
ReDim Preserve Mesh(4).PolyIndex(UBound(Mesh(4).Faces))
For J = 0 To UBound(Mesh(4).Faces) - 1
Mesh(4).PolyIndex(J).point1 = Mesh(4).Faces(J).p1.face
Mesh(4).PolyIndex(J).point2 = Mesh(4).Faces(J).p2.face
Mesh(4).PolyIndex(J).point3 = Mesh(4).Faces(J).p3.face
Next J



Finish:
End Sub


Public Sub process_mesh5()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M5) Then GoTo Finish
Get #M5, pPos, PhraseHolder
pPos = pPos + 1
Loop
'get name length
pPos = pPos + 21
Get M5, pPos, lenName

ReDim Preserve Mesh(5)
Mesh(5).name = Space(lenName)

pPos = pPos + 2
Get M5, pPos, Mesh(5).name

pPos = pPos + lenName + 96


Get M5, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(5).vertices(numvert)
Mesh(5).beginmesh = 102
Mesh(5).numvert = numvert
For J = 0 To numvert - 1
    Get M5, pPos, Mesh(5).vertices(J)
    pPos = pPos + 12
Next J

Get M5, pPos, numUv
pPos = pPos + 4
ReDim Mesh(5).uv(numUv)
Mesh(5).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M5, pPos, Mesh(5).uv(J)
    pPos = pPos + 8
Next J

Get M5, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(5).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M5, pPos, Mesh(5).Faces(J)
    pPos = pPos + 29
Next J

Close #M5

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(5).vertices) - 1
Mesh(5).vertices(R).x = (Mesh(5).vertices(R).x * matOut.m11) + (Mesh(5).vertices(R).y * matOut.m21) + (Mesh(5).vertices(R).z * matOut.m31) + matOut.m41
Mesh(5).vertices(R).y = (Mesh(5).vertices(R).x * matOut.m12) + (Mesh(5).vertices(R).y * matOut.m22) + (Mesh(5).vertices(R).z * matOut.m32) + matOut.m42
Mesh(5).vertices(R).z = (Mesh(5).vertices(R).x * matOut.m13) + (Mesh(5).vertices(R).y * matOut.m23) + (Mesh(5).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(5).FaceNormals(numFaces)
ReDim Preserve Mesh(5).PlanePoints(numFaces)
Mesh(5).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(5).FaceNormals) - 1
Vector1.x = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).x
Vector1.y = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).y
Vector1.z = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).z
Vector2.x = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).x
Vector2.y = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).y
Vector2.z = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).z
Vector3.x = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).x
Vector3.y = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).y
Vector3.z = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(5).FaceNormals(R).x = vOutput.x
Mesh(5).FaceNormals(R).y = vOutput.y
Mesh(5).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(5).PlanePoints) - 1
pVector1.x = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).x
pVector1.y = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).y
pVector1.z = Mesh(5).vertices(Mesh(5).Faces(R).p1.face).z
pVector2.x = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).x
pVector2.y = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).y
pVector2.z = Mesh(5).vertices(Mesh(5).Faces(R).p2.face).z
pVector3.x = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).x
pVector3.y = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).y
pVector3.z = Mesh(5).vertices(Mesh(5).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(5).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(5).vNormals(UBound(Mesh(5).vertices))
Mesh(5).PointNormalCount = UBound(Mesh(5).vertices)
For R = 0 To UBound(Mesh(5).vertices) - 1
D3DXVec3Normalize Mesh(5).vNormals(R), Mesh(5).vertices(R)
Next R

Mesh(5).ModelSurfaceRef = 319745
Mesh(5).Unknown3c = 12
Mesh(5).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(5).TextureNameLength = 6
Mesh(5).TextureName = uvname(3)
Mesh(5).End_Mesh = 0
Mesh(5).blank = 0
Mesh(5).dataLength = UBound(Mesh(5).Faces) * 3
Mesh(5).polyspacer = 0

'fill face points
ReDim Preserve Mesh(5).PolyIndex(UBound(Mesh(5).Faces))
For J = 0 To UBound(Mesh(5).Faces) - 1
Mesh(5).PolyIndex(J).point1 = Mesh(5).Faces(J).p1.face
Mesh(5).PolyIndex(J).point2 = Mesh(5).Faces(J).p2.face
Mesh(5).PolyIndex(J).point3 = Mesh(5).Faces(J).p3.face
Next J



Finish:
End Sub



Public Sub process_mesh6()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M6) Then GoTo Finish
Get #M6, pPos, PhraseHolder
pPos = pPos + 1
Loop
'get name length
pPos = pPos + 21
Get M6, pPos, lenName

ReDim Preserve Mesh(6)
Mesh(6).name = Space(lenName)

pPos = pPos + 2
Get M6, pPos, Mesh(6).name

pPos = pPos + lenName + 96


Get M6, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(6).vertices(numvert)
Mesh(6).beginmesh = 102
Mesh(6).numvert = numvert
For J = 0 To numvert - 1
    Get M6, pPos, Mesh(6).vertices(J)
    pPos = pPos + 12
Next J

Get M6, pPos, numUv
pPos = pPos + 4
ReDim Mesh(6).uv(numUv)
Mesh(6).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M6, pPos, Mesh(6).uv(J)
    pPos = pPos + 8
Next J

Get M6, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(6).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M6, pPos, Mesh(6).Faces(J)
    pPos = pPos + 29
Next J

Close #M6

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(6).vertices) - 1
Mesh(6).vertices(R).x = (Mesh(6).vertices(R).x * matOut.m11) + (Mesh(6).vertices(R).y * matOut.m21) + (Mesh(6).vertices(R).z * matOut.m31) + matOut.m41
Mesh(6).vertices(R).y = (Mesh(6).vertices(R).x * matOut.m12) + (Mesh(6).vertices(R).y * matOut.m22) + (Mesh(6).vertices(R).z * matOut.m32) + matOut.m42
Mesh(6).vertices(R).z = (Mesh(6).vertices(R).x * matOut.m13) + (Mesh(6).vertices(R).y * matOut.m23) + (Mesh(6).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(6).FaceNormals(numFaces)
ReDim Preserve Mesh(6).PlanePoints(numFaces)
Mesh(6).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(6).FaceNormals) - 1
Vector1.x = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).x
Vector1.y = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).y
Vector1.z = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).z
Vector2.x = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).x
Vector2.y = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).y
Vector2.z = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).z
Vector3.x = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).x
Vector3.y = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).y
Vector3.z = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(6).FaceNormals(R).x = vOutput.x
Mesh(6).FaceNormals(R).y = vOutput.y
Mesh(6).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(6).PlanePoints) - 1
pVector1.x = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).x
pVector1.y = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).y
pVector1.z = Mesh(6).vertices(Mesh(6).Faces(R).p1.face).z
pVector2.x = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).x
pVector2.y = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).y
pVector2.z = Mesh(6).vertices(Mesh(6).Faces(R).p2.face).z
pVector3.x = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).x
pVector3.y = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).y
pVector3.z = Mesh(6).vertices(Mesh(6).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(6).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(6).vNormals(UBound(Mesh(6).vertices))
Mesh(6).PointNormalCount = UBound(Mesh(6).vertices)
For R = 0 To UBound(Mesh(6).vertices) - 1
D3DXVec3Normalize Mesh(6).vNormals(R), Mesh(6).vertices(R)
Next R

Mesh(6).ModelSurfaceRef = 319745
Mesh(6).Unknown3c = 12
Mesh(6).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(6).TextureNameLength = 6
Mesh(6).TextureName = uvname(3)
Mesh(6).End_Mesh = 0
Mesh(6).blank = 0
Mesh(6).dataLength = UBound(Mesh(6).Faces) * 3
Mesh(6).polyspacer = 0

'fill face points
ReDim Preserve Mesh(6).PolyIndex(UBound(Mesh(6).Faces))
For J = 0 To UBound(Mesh(6).Faces) - 1
Mesh(6).PolyIndex(J).point1 = Mesh(6).Faces(J).p1.face
Mesh(6).PolyIndex(J).point2 = Mesh(6).Faces(J).p2.face
Mesh(6).PolyIndex(J).point3 = Mesh(6).Faces(J).p3.face
Next J



Finish:
End Sub



Public Sub process_mesh7()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M7) Then GoTo Finish
Get #M7, pPos, PhraseHolder
pPos = pPos + 1
Loop
'get name length
pPos = pPos + 21
Get M7, pPos, lenName

ReDim Preserve Mesh(7)
Mesh(7).name = Space(lenName)

pPos = pPos + 2
Get M7, pPos, Mesh(7).name

pPos = pPos + lenName + 96


Get M7, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(7).vertices(numvert)
Mesh(7).beginmesh = 102
Mesh(7).numvert = numvert
For J = 0 To numvert - 1
    Get M7, pPos, Mesh(7).vertices(J)
    pPos = pPos + 12
Next J

Get M7, pPos, numUv
pPos = pPos + 4
ReDim Mesh(7).uv(numUv)
Mesh(7).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M7, pPos, Mesh(7).uv(J)
    pPos = pPos + 8
Next J

Get M7, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(7).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M7, pPos, Mesh(7).Faces(J)
    pPos = pPos + 29
Next J

Close #M5

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(7).vertices) - 1
Mesh(7).vertices(R).x = (Mesh(7).vertices(R).x * matOut.m11) + (Mesh(7).vertices(R).y * matOut.m21) + (Mesh(7).vertices(R).z * matOut.m31) + matOut.m41
Mesh(7).vertices(R).y = (Mesh(7).vertices(R).x * matOut.m12) + (Mesh(7).vertices(R).y * matOut.m22) + (Mesh(7).vertices(R).z * matOut.m32) + matOut.m42
Mesh(7).vertices(R).z = (Mesh(7).vertices(R).x * matOut.m13) + (Mesh(7).vertices(R).y * matOut.m23) + (Mesh(7).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(7).FaceNormals(numFaces)
ReDim Preserve Mesh(7).PlanePoints(numFaces)
Mesh(7).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(7).FaceNormals) - 1
Vector1.x = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).x
Vector1.y = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).y
Vector1.z = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).z
Vector2.x = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).x
Vector2.y = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).y
Vector2.z = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).z
Vector3.x = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).x
Vector3.y = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).y
Vector3.z = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(7).FaceNormals(R).x = vOutput.x
Mesh(7).FaceNormals(R).y = vOutput.y
Mesh(7).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(7).PlanePoints) - 1
pVector1.x = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).x
pVector1.y = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).y
pVector1.z = Mesh(7).vertices(Mesh(7).Faces(R).p1.face).z
pVector2.x = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).x
pVector2.y = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).y
pVector2.z = Mesh(7).vertices(Mesh(7).Faces(R).p2.face).z
pVector3.x = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).x
pVector3.y = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).y
pVector3.z = Mesh(7).vertices(Mesh(7).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(7).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(7).vNormals(UBound(Mesh(7).vertices))
Mesh(7).PointNormalCount = UBound(Mesh(7).vertices)
For R = 0 To UBound(Mesh(7).vertices) - 1
D3DXVec3Normalize Mesh(7).vNormals(R), Mesh(7).vertices(R)
Next R

Mesh(7).ModelSurfaceRef = 319745
Mesh(7).Unknown3c = 12
Mesh(7).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(7).TextureNameLength = 6
Mesh(7).TextureName = uvname(3)
Mesh(7).End_Mesh = 0
Mesh(7).blank = 0
Mesh(7).dataLength = UBound(Mesh(7).Faces) * 3
Mesh(7).polyspacer = 0

'fill face points
ReDim Preserve Mesh(7).PolyIndex(UBound(Mesh(7).Faces))
For J = 0 To UBound(Mesh(7).Faces) - 1
Mesh(7).PolyIndex(J).point1 = Mesh(7).Faces(J).p1.face
Mesh(7).PolyIndex(J).point2 = Mesh(7).Faces(J).p2.face
Mesh(7).PolyIndex(J).point3 = Mesh(7).Faces(J).p3.face
Next J



Finish:
End Sub



Public Sub process_mesh8()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M8) Then GoTo Finish
Get #M8, pPos, PhraseHolder
pPos = pPos + 1
Loop
'get name length
pPos = pPos + 21
Get M8, pPos, lenName

ReDim Preserve Mesh(8)
Mesh(8).name = Space(lenName)

pPos = pPos + 2
Get M8, pPos, Mesh(8).name

pPos = pPos + lenName + 96


Get M8, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(8).vertices(numvert)
Mesh(8).beginmesh = 102
Mesh(8).numvert = numvert
For J = 0 To numvert - 1
    Get M8, pPos, Mesh(8).vertices(J)
    pPos = pPos + 12
Next J

Get M8, pPos, numUv
pPos = pPos + 4
ReDim Mesh(8).uv(numUv)
Mesh(8).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M8, pPos, Mesh(8).uv(J)
    pPos = pPos + 8
Next J

Get M8, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(8).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M8, pPos, Mesh(8).Faces(J)
    pPos = pPos + 29
Next J

Close #M8

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(8).vertices) - 1
Mesh(8).vertices(R).x = (Mesh(8).vertices(R).x * matOut.m11) + (Mesh(8).vertices(R).y * matOut.m21) + (Mesh(8).vertices(R).z * matOut.m31) + matOut.m41
Mesh(8).vertices(R).y = (Mesh(8).vertices(R).x * matOut.m12) + (Mesh(8).vertices(R).y * matOut.m22) + (Mesh(8).vertices(R).z * matOut.m32) + matOut.m42
Mesh(8).vertices(R).z = (Mesh(8).vertices(R).x * matOut.m13) + (Mesh(8).vertices(R).y * matOut.m23) + (Mesh(8).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(8).FaceNormals(numFaces)
ReDim Preserve Mesh(8).PlanePoints(numFaces)
Mesh(8).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(8).FaceNormals) - 1
Vector1.x = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).x
Vector1.y = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).y
Vector1.z = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).z
Vector2.x = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).x
Vector2.y = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).y
Vector2.z = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).z
Vector3.x = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).x
Vector3.y = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).y
Vector3.z = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(8).FaceNormals(R).x = vOutput.x
Mesh(8).FaceNormals(R).y = vOutput.y
Mesh(8).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(8).PlanePoints) - 1
pVector1.x = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).x
pVector1.y = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).y
pVector1.z = Mesh(8).vertices(Mesh(8).Faces(R).p1.face).z
pVector2.x = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).x
pVector2.y = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).y
pVector2.z = Mesh(8).vertices(Mesh(8).Faces(R).p2.face).z
pVector3.x = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).x
pVector3.y = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).y
pVector3.z = Mesh(8).vertices(Mesh(8).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(8).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(8).vNormals(UBound(Mesh(8).vertices))
Mesh(8).PointNormalCount = UBound(Mesh(8).vertices)
For R = 0 To UBound(Mesh(8).vertices) - 1
D3DXVec3Normalize Mesh(8).vNormals(R), Mesh(8).vertices(R)
Next R

Mesh(8).ModelSurfaceRef = 319745
Mesh(8).Unknown3c = 12
Mesh(8).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(8).TextureNameLength = 6
Mesh(8).TextureName = uvname(3)
Mesh(8).End_Mesh = 0
Mesh(8).blank = 0
Mesh(8).dataLength = UBound(Mesh(8).Faces) * 3
Mesh(8).polyspacer = 0

'fill face points
ReDim Preserve Mesh(8).PolyIndex(UBound(Mesh(8).Faces))
For J = 0 To UBound(Mesh(8).Faces) - 1
Mesh(8).PolyIndex(J).point1 = Mesh(8).Faces(J).p1.face
Mesh(8).PolyIndex(J).point2 = Mesh(8).Faces(J).p2.face
Mesh(8).PolyIndex(J).point3 = Mesh(8).Faces(J).p3.face
Next J



Finish:
End Sub



Public Sub process_mesh9()
Dim I As Integer
Dim J As Integer
Dim R As Integer
Dim pPos As Long
Dim lenName As Byte
Dim tmpName As String
Dim numvert As Long
Dim numUv As Long
Dim numFaces As Long
Dim PhraseHolder As String
Dim PhraseName As String
Dim Counter As Integer
Dim Vector1 As UnlitVertex
Dim Vector2 As UnlitVertex
Dim Vector3 As UnlitVertex
Dim vOutput As D3DVECTOR
Dim pVector1 As D3DVECTOR
Dim pVector2 As D3DVECTOR
Dim pVector3 As D3DVECTOR
Dim matOut As D3DMATRIX

PhraseName = "PolH"
PhraseHolder = Space(Len(PhraseName))
pPos = 1

Do Until PhraseHolder = PhraseName
If EOF(M9) Then GoTo Finish
Get #M9, pPos, PhraseHolder
pPos = pPos + 1
Loop
'get name length
pPos = pPos + 21
Get M9, pPos, lenName

ReDim Preserve Mesh(9)
Mesh(9).name = Space(lenName)

pPos = pPos + 2
Get M9, pPos, Mesh(9).name

pPos = pPos + lenName + 96


Get M9, pPos, numvert
pPos = pPos + 4


ReDim Preserve Mesh(9).vertices(numvert)
Mesh(9).beginmesh = 102
Mesh(9).numvert = numvert
For J = 0 To numvert - 1
    Get M9, pPos, Mesh(9).vertices(J)
    pPos = pPos + 12
Next J

Get M9, pPos, numUv
pPos = pPos + 4
ReDim Mesh(9).uv(numUv)
Mesh(9).UVPointCount = numUv
For J = 0 To numUv - 1
    Get M9, pPos, Mesh(9).uv(J)
    pPos = pPos + 8
Next J

Get M9, pPos, numFaces
pPos = pPos + 4
ReDim Mesh(9).Faces(numFaces)
For J = 0 To numFaces - 1
    Get M9, pPos, Mesh(9).Faces(J)
    pPos = pPos + 29
Next J

Close #M9

D3DXMatrixIdentity matOut
For R = 0 To UBound(Mesh(9).vertices) - 1
Mesh(9).vertices(R).x = (Mesh(9).vertices(R).x * matOut.m11) + (Mesh(9).vertices(R).y * matOut.m21) + (Mesh(9).vertices(R).z * matOut.m31) + matOut.m41
Mesh(9).vertices(R).y = (Mesh(9).vertices(R).x * matOut.m12) + (Mesh(9).vertices(R).y * matOut.m22) + (Mesh(9).vertices(R).z * matOut.m32) + matOut.m42
Mesh(9).vertices(R).z = (Mesh(9).vertices(R).x * matOut.m13) + (Mesh(9).vertices(R).y * matOut.m23) + (Mesh(9).vertices(R).z * matOut.m33) + matOut.m43
Next R


ReDim Preserve Mesh(9).FaceNormals(numFaces)
ReDim Preserve Mesh(9).PlanePoints(numFaces)
Mesh(9).PolyNormalCount = numFaces

For R = 0 To UBound(Mesh(9).FaceNormals) - 1
Vector1.x = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).x
Vector1.y = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).y
Vector1.z = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).z
Vector2.x = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).x
Vector2.y = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).y
Vector2.z = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).z
Vector3.x = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).x
Vector3.y = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).y
Vector3.z = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).z
vOutput = GenerateTriangleNormals(Vector1, Vector2, Vector3)
Mesh(9).FaceNormals(R).x = vOutput.x
Mesh(9).FaceNormals(R).y = vOutput.y
Mesh(9).FaceNormals(R).z = vOutput.z
Next R

For R = 0 To UBound(Mesh(9).PlanePoints) - 1
pVector1.x = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).x
pVector1.y = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).y
pVector1.z = Mesh(9).vertices(Mesh(9).Faces(R).p1.face).z
pVector2.x = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).x
pVector2.y = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).y
pVector2.z = Mesh(9).vertices(Mesh(9).Faces(R).p2.face).z
pVector3.x = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).x
pVector3.y = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).y
pVector3.z = Mesh(9).vertices(Mesh(9).Faces(R).p3.face).z
D3DXPlaneFromPoints Mesh(9).PlanePoints(R), pVector1, pVector2, pVector3
Next R

'get vertex normals
ReDim Preserve Mesh(9).vNormals(UBound(Mesh(9).vertices))
Mesh(9).PointNormalCount = UBound(Mesh(9).vertices)
For R = 0 To UBound(Mesh(9).vertices) - 1
D3DXVec3Normalize Mesh(9).vNormals(R), Mesh(9).vertices(R)
Next R

Mesh(9).ModelSurfaceRef = 319745
Mesh(9).Unknown3c = 12
Mesh(9).UnknownTexture = Chr$(255) & Chr$(255) & Chr$(33) & Chr$(47) & Chr$(255) & Chr$(255) _
& Chr$(255) & Chr$(255) & Chr$(17) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(31) & Chr$(128) _
& Chr$(0) & Chr$(0) & Chr$(255) & Chr$(255) & Chr$(255) & Chr$(255)
Mesh(9).TextureNameLength = 6
Mesh(9).TextureName = uvname(3)
Mesh(9).End_Mesh = 0
Mesh(9).blank = 0
Mesh(9).dataLength = UBound(Mesh(9).Faces) * 3
Mesh(9).polyspacer = 0

'fill face points
ReDim Preserve Mesh(9).PolyIndex(UBound(Mesh(9).Faces))
For J = 0 To UBound(Mesh(9).Faces) - 1
Mesh(9).PolyIndex(J).point1 = Mesh(9).Faces(J).p1.face
Mesh(9).PolyIndex(J).point2 = Mesh(9).Faces(J).p2.face
Mesh(9).PolyIndex(J).point3 = Mesh(9).Faces(J).p3.face
Next J



Finish:
End Sub


Private Sub cmdBuild_Click()
Dim dSize As Long
Dim I As Integer
Dim J As Integer
Dim pPos As Long


With LodBlock
.BeginLODvalue = txtLodb
.EndLODvalue = txtlode
.DataBlockSize = 1000
.Begin_LOD = 75
.MeshCount = UBound(Mesh) + 1
End With

With ErfHeader
.FType1 = Chr$(35) & Chr$(70) & Chr$(82) & Chr$(69)
.UnknownHDR1 = 14
.UnknownHDR2 = 144
.UnknownHDR3 = 5
.XValue = txtPx
.YValue = txtPy
.ZValue = txtPz
.Radius = txtRadius
.LODCount = 1
.FType2 = Chr$(35) & Chr$(82) & Chr$(76) & Chr$(77)
.mType = 18
End With

TF = FreeFile
T_Filename = App.Path & "\" & "output.erf"
Open T_Filename For Binary As #TF

Put TF, , ErfHeader
Put TF, , LodBlock

For I = 0 To UBound(Mesh)

Put TF, , Mesh(I).beginmesh
Put TF, , Mesh(I).numvert

For J = 0 To UBound(Mesh(I).vertices) - 1
Put TF, , Mesh(I).vertices(J).x
Put TF, , Mesh(I).vertices(J).z
Put TF, , Mesh(I).vertices(J).y
Next J

Put TF, , Mesh(I).UVPointCount
For J = 0 To UBound(Mesh(I).uv) - 1
Put TF, , Mesh(I).uv(J).U
Put TF, , (1 - Mesh(I).uv(J).V)
    Debug.Print Mesh(0).uv(J).U
    Debug.Print Mesh(0).uv(J).V
Next J

Put TF, , Mesh(I).ModelSurfaceRef
Put TF, , Mesh(I).Unknown3c
Put TF, , Mesh(I).UnknownTexture

Put TF, , Mesh(I).TextureNameLength
Put TF, , Mesh(I).TextureName
Put TF, , Mesh(I).End_Mesh
Put TF, , Mesh(I).blank
Put TF, , Mesh(I).dataLength

For J = 0 To UBound(Mesh(I).PolyIndex) - 1
Put TF, , Mesh(I).PolyIndex(J).point1
Put TF, , Mesh(I).PolyIndex(J).point2
Put TF, , Mesh(I).PolyIndex(J).point3
Next J

Put TF, , Mesh(I).PolyNormalCount

For J = 0 To UBound(Mesh(I).PlanePoints) - 1
Put TF, , -Mesh(I).PlanePoints(J).a
Put TF, , -Mesh(I).PlanePoints(J).c
Put TF, , -Mesh(I).PlanePoints(J).b
Put TF, , Mesh(I).PlanePoints(J).d
Next J

Put TF, , Mesh(I).polyspacer
Put TF, , Mesh(I).PointNormalCount

For J = 0 To UBound(Mesh(I).vNormals) - 1
Put TF, , Mesh(I).vNormals(J).x
Put TF, , Mesh(I).vNormals(J).z
Put TF, , Mesh(I).vNormals(J).y
Next J

Next I
Close TF
End Sub

Private Sub cmdMesh0_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh0_Filename = .FileName
    
    End With

M0 = FreeFile
Open mesh0_Filename For Binary As #M0
MeshCount = MeshCount + 1
cmdMesh1.Enabled = True
cmdUpdate.Enabled = True
End Sub
Private Sub cmdMesh1_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh1_Filename = .FileName
    
    End With

M1 = FreeFile
Open mesh1_Filename For Binary As #M1
MeshCount = MeshCount + 1

cmdMesh2.Enabled = True

End Sub
Private Sub cmdMesh2_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh2_Filename = .FileName
        
    End With

M2 = FreeFile
Open mesh2_Filename For Binary As #M2
MeshCount = MeshCount + 1

cmdMesh3.Enabled = True

End Sub
Private Sub cmdMesh3_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh3_Filename = .FileName
    End With

M3 = FreeFile
Open mesh3_Filename For Binary As #M3
MeshCount = MeshCount + 1

cmdMesh4.Enabled = True
End Sub
Private Sub cmdMesh4_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh4_Filename = .FileName
    End With

M4 = FreeFile
Open mesh4_Filename For Binary As #M4
MeshCount = MeshCount + 1
cmdMesh5.Enabled = True
End Sub
Private Sub cmdMesh5_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh5_Filename = .FileName
    End With

M5 = FreeFile
Open mesh5_Filename For Binary As #M5
MeshCount = MeshCount + 1
cmdMesh6.Enabled = True
End Sub
Private Sub cmdMesh6_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh6_Filename = .FileName
    End With

M6 = FreeFile
Open mesh6_Filename For Binary As #M6
MeshCount = MeshCount + 1
cmdMesh7.Enabled = True
End Sub
Private Sub cmdMesh7_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh7_Filename = .FileName
    End With

M7 = FreeFile
Open mesh7_Filename For Binary As #M7
MeshCount = MeshCount + 1
cmdMesh8.Enabled = True
End Sub
Private Sub cmdMesh8_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh8_Filename = .FileName
    End With

M8 = FreeFile
Open mesh8_Filename For Binary As #M8
MeshCount = MeshCount + 1
cmdMesh9.Enabled = True
End Sub
Private Sub cmdMesh9_Click()
Dim FN As String

    With frmMain.CommonDialog1
        .flags = cdlOFNExplorer + cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNPathMustExist
        .MaxFileSize = 200
        .CancelError = True
        .FileName = ""
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        
        mesh9_Filename = .FileName
    End With

M9 = FreeFile
Open mesh9_Filename For Binary As #M9
MeshCount = MeshCount + 1

End Sub

Private Sub cmdUpdate_Click()
Dim I As Integer


Select Case MeshCount
Case Is = 1
process_mesh0
Case Is = 2
process_mesh0
process_mesh1
Case Is = 3
process_mesh0
process_mesh1
process_mesh2
Case Is = 4
process_mesh0
process_mesh1
process_mesh2
process_mesh3
Case Is = 5
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
Case Is = 6
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
process_mesh5
Case Is = 7
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
process_mesh5
process_mesh6
Case Is = 8
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
process_mesh5
process_mesh6
process_mesh7
Case Is = 9
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
process_mesh5
process_mesh6
process_mesh7
process_mesh8
Case Is = 10
process_mesh0
process_mesh1
process_mesh2
process_mesh3
process_mesh4
process_mesh5
process_mesh6
process_mesh7
process_mesh8
process_mesh9
End Select

For I = 0 To UBound(Mesh)
Mesh(I).TextureName = uvname(I).Text
Mesh(I).TextureNameLength = Len(Mesh(I).TextureName)
Next I
cmdBuild.Enabled = True

End Sub

Private Sub Form_Load()
uvname(0).Text = "@atha0"
uvname(1).Text = "@atha0"
uvname(2).Text = "@atha0"
uvname(3).Text = "@atha0"
uvname(4).Text = "@atha0"
uvname(5).Text = "@atha0"
uvname(6).Text = "@atha0"
uvname(7).Text = "@atha0"
uvname(8).Text = "@atha0"
uvname(9).Text = "@atha0"
cmdMesh1.Enabled = False
cmdMesh2.Enabled = False
cmdMesh3.Enabled = False
cmdMesh4.Enabled = False
cmdMesh5.Enabled = False
cmdMesh6.Enabled = False
cmdMesh7.Enabled = False
cmdMesh8.Enabled = False
cmdMesh9.Enabled = False
cmdUpdate.Enabled = False
cmdBuild.Enabled = False
End Sub




