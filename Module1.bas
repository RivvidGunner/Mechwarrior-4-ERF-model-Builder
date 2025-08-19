Attribute VB_Name = "Module1"
Public Const Unlit_FVF = (D3DFVF_XYZ Or D3DFVF_NORMAL Or D3DFVF_TEX1)
Public Type UnlitVertex
    x As Single
    y As Single
    z As Single
    nx As Single
    ny As Single
    nz As Single
    tu As Single
    tv As Single
End Type

Public Type POINT_POLY_RELATION
point1 As Byte
point2 As Byte
point3 As Byte
End Type

Public Type UV_Values
U As Single
V As Single
End Type

Public Type fIndexes
face As Long
uv As Long
End Type

Public Type face
Flagsbyte As Byte
numvert As Integer
MaterialIndex As Integer
p1 As fIndexes
p2 As fIndexes
p3 As fIndexes
End Type

Public Type mMesh
center As D3DVECTOR
rot As D3DVECTOR
name As String
ModelSurfaceRef As Long
Unknown3c As Byte
UnknownTexture As String * 20
TextureNameLength As Long
TextureName As String
End_Mesh As Long
blank As Byte
dataLength As Long
UVPointCount As Long
beginmesh As Long
numvert As Long
vertices() As D3DVECTOR
uv() As UV_Values
Faces() As face
FaceNormals() As D3DVECTOR
PlanePoints() As D3DPLANE
vNormals() As D3DVECTOR
PolyNormalCount As Long
PointNormalCount As Long
polyspacer As Long
PolyIndex() As POINT_POLY_RELATION
End Type

Public Type mLOD_BLOCK
BeginLODvalue As Single
EndLODvalue As Single
DataBlockSize As Long
Begin_LOD As Long
MeshCount As Byte
End Type

Public Type mERFFILEHEADER
FType1 As String * 4
UnknownHDR1 As Long
UnknownHDR2 As Long
UnknownHDR3 As Long
XValue As Single
YValue As Single
ZValue As Single
Radius As Single
LODCount As Integer
FType2 As String * 4
mType As Long
End Type

Public Function GenerateTriangleNormals(p0 As UnlitVertex, p1 As UnlitVertex, p2 As UnlitVertex) As D3DVECTOR


'//0. Variables required
    Dim v01 As D3DVECTOR 'Vector from points 0 to 1
    Dim v02 As D3DVECTOR 'Vector from points 0 to 2
    Dim vNorm As D3DVECTOR 'The final vector


'//1. Create the vectors from points 0 to 1 and 0 to 2
    D3DXVec3Subtract v01, MakeVector(p1.x, p1.y, p1.z), MakeVector(p0.x, p0.y, p0.z)
    D3DXVec3Subtract v02, MakeVector(p2.x, p2.y, p2.z), MakeVector(p0.x, p0.y, p0.z)


'//2. Get the cross product
    D3DXVec3Cross vNorm, v01, v02


'//3. Normalize this vector
    D3DXVec3Normalize vNorm, vNorm


'//4. Return the value
    GenerateTriangleNormals.x = vNorm.x
    GenerateTriangleNormals.y = vNorm.y
    GenerateTriangleNormals.z = vNorm.z


End Function
Public Function MakeVector(ByRef x As Single, ByRef y As Single, ByRef z As Single) As D3DVECTOR
    MakeVector.x = x: MakeVector.y = y: MakeVector.z = z
End Function


