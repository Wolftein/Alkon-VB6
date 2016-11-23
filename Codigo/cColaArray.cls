VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CColaArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Argentum Online 0.14.0
'Copyright (C) 2002 Márquez Pablo Ignacio
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the Affero General Public License;
'either version 1 of the License, or any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'Affero General Public License for more details.
'
'You should have received a copy of the Affero General Public License
'along with this program; if not, you can find it at http://www.affero.org/oagpl.html
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez
Option Explicit

Private m_maxelem As Long

Private m_array() As String
Private m_lastelem As Integer
Private m_firstelem As Integer
Private m_size As Integer

Public Function IsEmpty() As Boolean
On Error GoTo ErrHandler
  
IsEmpty = m_size = 0
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsEmpty de cColaArray.cls")
End Function

Public Function IsFull() As Boolean
'IsFull = m_lastelem = m_maxelem
On Error GoTo ErrHandler
  
IsFull = m_size = m_maxelem
  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function IsFull de cColaArray.cls")
End Function

Public Function Push(ByVal aString As String) As Boolean
On Error GoTo ErrHandler
  

If Not Me.IsFull Then
    
    If Me.IsEmpty Then m_firstelem = 1
    
    m_lastelem = m_lastelem + 1
    If (m_lastelem > m_maxelem) Then m_lastelem = m_lastelem - m_maxelem
    m_size = m_size + 1
    m_array(m_lastelem) = aString
    
    Push = True
Else
    Push = False
End If


  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function Push de cColaArray.cls")
End Function

Public Function Pop() As String
On Error GoTo ErrHandler
  

If Not Me.IsEmpty Then
    
    Pop = m_array(m_firstelem)
    m_firstelem = m_firstelem + 1
    If (m_firstelem > m_maxelem) Then m_firstelem = m_firstelem - m_maxelem
    m_size = m_size - 1
    
    'If m_firstelem > m_lastelem And m_size = 0 Then
    If m_size = 0 Then
            m_lastelem = 0
            m_firstelem = 0
            m_size = 0
    End If
Else
    Pop = vbNullString
    
End If

  
  Exit Function
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Function Pop de cColaArray.cls")
End Function

Private Sub Class_Initialize()
m_lastelem = 0
m_firstelem = 0
m_size = 0
m_maxelem = 300

On Error GoTo ErrHandler
  
ReDim m_array(1 To m_maxelem)
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error"  & Err.Number & "(" & Err.Description & ") en Sub Class_Initialize de cColaArray.cls")
End Sub

Public Property Get MaxElems() As Long
MaxElems = m_maxelem
End Property

Public Property Let MaxElems(ByVal lNewValue As Long)
m_maxelem = lNewValue
ReDim Preserve m_array(1 To m_maxelem)

End Property
