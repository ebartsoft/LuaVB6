Attribute VB_Name = "Common"
Option Explicit

'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||                LUA in VB6        \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       by EBArtSoft@ + AI       \
'//  \O_\/         Copyright © 2006 - 2026     \
'\\  || ||        https://www.ebartsoft.com     \
' \==||=||==/  oouuuunnnnnnnnmmmmmmmmmmmmmmmmmmmm\
' ===========
'==== E.B ====
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
'                            AI ASSISTANCE
'
'                  OpenCode - DeepSeek V4.1 Flash 1017
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
' MIT License
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in
' all copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
' THE SOFTWARE.
'

Private mLockedObject As Collection

'================================================
' Main
'================================================
Public Sub Main()
    #If DEVMODE Then
        DevLog "Main"
    #End If
    ConfInit
    CtypeInit
    If Not CrtInit Then
        #If DEVMODE Then
            DevLog "CrtInit failed"
        #End If
    End If
End Sub

'================================================
' DevLog
'================================================
Private Sub DevLog(ByRef v As String)
    MessageBox 0, v, vbNullString, vbExclamation
End Sub

'================================================
' DllGetClassObject_
'================================================
'Private Function DllGetClassObject_(ByRef a As CLSID, ByRef b As CLSID, ByRef c As IClassFactory) As Long
Private Function DllGetClassObject_(ByRef a As CLSID, ByRef b As CLSID, ByVal c As Long) As Long
    rnd
End Function

'================================================
' AdrsOf
'================================================
Private Function AdrsOf(ByVal pAddressOf As Long) As Long
    AdrsOf = pAddressOf
End Function

'====================================================
' RtSetProcAddress
'====================================================
Private Sub RtSetProcAddress(ByVal pSrc As Long, ByVal pNew As Long)
    Dim vPro As Long
    If (pSrc = 0) Or (pNew = 0) Then Exit Sub
    VirtualProtect ByVal pSrc, 5, 64, vPro
    MemoryCopy ByVal pSrc, 233&, 1
    MemoryCopy ByVal pSrc + 1, pNew - pSrc - 5, 4
    VirtualProtect ByVal pSrc, 5, vPro, 0
End Sub

'================================================
' GetDllHandle
'================================================
Private Function GetDllHandle() As Long
    Dim e As MEMORY_BASIC_INFORMATION
    VirtualQuery ByVal AdrsOf(AddressOf DllGetClassObject_), e, Len(e)
    GetDllHandle = e.AllocationBase
End Function

'================================================
' StartVBRuntime
'================================================
Public Sub StartVBRuntime()
    Dim f                   As IClassFactory
    Dim vIClassFactory      As CLSID
    Dim vIDummy             As CLSID
    Dim vDllGetClassObject  As Long
    Dim vModuleHandle       As Long
    
    If mLockedObject Is Nothing Then
        
        #If DEVMODE Then
            DevLog "StartVBRuntime"
        #End If
        
        CoInitialize 0
        
        With vIClassFactory '{00000001-0000-0000-C000-000000000046}
            .Data1 = &H1&
            .Data4(0) = &HC0&
            .Data4(7) = &H46&
        End With
    
        vModuleHandle = GetDllHandle()
        If vModuleHandle <> 0 Then
            vDllGetClassObject = GetProcAddress(vModuleHandle, "DllGetClassObject")
            If vDllGetClassObject <> 0 Then
                RtSetProcAddress AddressOf DllGetClassObject_, vDllGetClassObject
                If DllGetClassObject_(vIDummy, vIClassFactory, VarPtr(f)) = 0 Then
                    Set mLockedObject = New Collection
                Else
                    ' It will fail but we don't care runtime is already initialized
                    Set mLockedObject = New Collection
                    #If DEVMODE Then
                        DevLog "DllGetClassObject() Failed"
                    #End If
                End If
            Else
                #If DEVMODE Then
                    DevLog "GetProcAddress() Failed"
                #End If
            End If
        Else
            #If DEVMODE Then
                DevLog "GetDllHandle() Failed"
            #End If
        End If
    
    End If
    
End Sub
