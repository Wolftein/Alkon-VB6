VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsAudio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'**************************************************************
' clsAudio.cls - Controls all audio using DirectSound and DirectMusic
'
' Designed and implemented by Juan Martín Sotuyo Dodero (Maraxus)
' (juansotuyo@hotmail.com)
'**************************************************************

'**************************************************************************
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'(at your option) any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'Affero General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'**************************************************************************

'16/03/2004 - Juan Martín Sotuyo Dodero (Maraxus) - (juansotuyo@gmail.com)
'   - First Release
'
'03/03/2007 - Juan Martín Sotuyo Dodero (Maraxus) - (juansotuyo@gmail.com)
'   - Add: Sound and Music activation / deactivation from within the class.
'   - Add: Documentation
'   - Change: Volume is no longer the dB amplification / atenuation to be
'           applied but a percentage for easier interaction with user.
'
'30/03/2008 - Juan Martín Sotuyo Dodero (Maraxus) - (juansotuyo@gmail.com)
'   - Add: 3D-like sound effects by altering frequency to emulate Doppler effect,
'           volume to emulate distance and panning for position.
'
'28/07/2008 - Franco Zeoli (Noich) - (zeolifranco@gmail.com)
'   -Add: Optional sound effects
'
'23/03/2010 - Torres Patricio(Pato) - (paatoo.torres@gmail.com)
'   -Add: ORE code to reproduce MP3

''
' Controls all audio using DirectSound and DirectMusic 7.
'
' @file     clsAudio.cls
' @author   Juan Martín Sotuyo Dodero (Maraxus) juansotuyo@gmail.com
' @version  1.2.1
' @date     20070303

Option Explicit

'Identificador del timer que checkea la reproduccion del audio.
Private MyTimerId As Long

''
' Maximum number of sound buffers to hold in memory at any time.
Private Const NumSoundBuffers As Byte = 30

''
' The distance at which the sound is inaudible.
Private Const MAX_DISTANCE_TO_SOURCE As Integer = 150

''
' The frequency variation coefficient for Doppler effect simulation.
Private Const DELTA_FQ As Integer = 75

''
' Custom sound buffer structure.
'
' @param    FileName    The name of the file loaded in this buffer
' @param    looping     Set to true if the sound will loop until stopped
' @param    X           The X position of the sound in map coordinates
' @param    Y           The Y position of the sound in map coordinates
' @param    normalFq    The frequency of the sound when not affected by Doppler effect.
' @param    Buffer      The DirectSoundBuffer object to wich the file is loaded
Private Type SoundBuffer
    FileName As String
    looping As Boolean
    x As Byte
    y As Byte
    normalFq As Long
    buffer As DirectSoundBuffer
End Type

''
' States how to set a sound's looping state.
'
' @param    Default     If wave is in memory use it's looping setting, otherwise false
' @param    Disabled    Never loop
' @param    Enabled     Loop until stopped
Public Enum LoopStyle
    Default = 0
    Disabled = 1
    Enabled = 2
End Enum

''
' Set to true once the object is created to prevent multiple initializations of the same object.
Dim inited As Boolean

''
'The one and only DirectSound object
Dim DirectSound As DirectSound

''
'Array of all existing sound buffers
Dim DSBuffers(1 To NumSoundBuffers) As SoundBuffer

''
'Directory from which to load sound files by default
Dim SoundPath As String

''
'The volume for sounds (FXs)
Dim SndVolume As Long

''
'DirectMusic's Performance object
Dim Performance As DirectMusicPerformance

''
'Currently loaded segment
Dim Segment As DirectMusicSegment

''
'The one and only DirectMusic Loader
Dim Loader As DirectMusicLoader

''
'State of the currently loaded segment
Dim SegState As DirectMusicSegmentState

''
'States wether music is supported by hardware or not
Dim Music As Boolean

''
'Directory from which to load music files by default
Dim MusicPath As String

''
'Last loaded music file. Used to be able to load it when music gets activated
Dim CurrentMusicFile As String

''
'States wether music is currently activated or not
Dim mActivated As Boolean

''
'States wether sound is currently activated or not
Dim sActivated As Boolean

''
'States the last position where the listener was in the X axis
Dim lastPosX As Integer

''
'States the last position where the listener was in the Y axis
Dim lastPosY As Integer

''
'States wether sound effects are currently activated or not
Dim sEffectsActivated As Boolean

''
'Determines wether last music played was a MP3 or not.
Private LastPlayMP3 As Boolean

'**** Used By MP3 Playing. *****
Dim IMC   As IMediaControl
Dim IBA   As IBasicAudio
Dim IME   As IMediaEvent
Dim IMPos As IMediaPosition

''
'Constructor. Performs no action at all.

Private Sub Class_Initialize()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'
'***************************************************
End Sub

''
'Destructor. Releases all created objects assuring no memory-leaks.

Private Sub Class_Terminate()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 12/31/09
'Destroy's all DirectMusic and DirectSound objects
'12/31/09 - Pato: Use StopWave method to prevent errors.
'***************************************************
On Error GoTo ErrHandler
  
On Local Error Resume Next
    'Stop every channel being used and destroy the buffer
    Call StopWave
    
    'Stop music
    Call Performance.Stop(Segment, SegState, 0, 0)
    
    Call Performance.CloseDown
    
    Set DirectSound = Nothing
    
    Set Segment = Nothing
    Set Performance = Nothing
    Set Loader = Nothing
    
    inited = False
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Class_Terminate de clsAudio.cls")
End Sub

''
'Initializes the clsAudio object.
'
' @param    dX          DirectX7 object to be used when creating the DirectSound and Directmusic objects.
' @param    hWnd        Handle to the window to be used by DirectMusic when playing midi files.
' @param    sound_path  Directory in wich to search for sound files.
' @param    music_path  Directory in wich to search for music files.
'
' @return   True if no errors occured, false otherwise.

Public Function Initialize(ByRef dX As DirectX7, ByVal hwnd As Long, ByVal sound_path As String, ByVal music_path As String) As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Creates all DS and DM objects
'***************************************************
On Error GoTo ErrHandler
    
    ' Prevent multiple creations
    If inited Then Exit Function
    
    'Validate DX object
    If dX Is Nothing Then GoTo ErrHandler
    
    'Initialize DirectSound
    Set DirectSound = dX.DirectSoundCreate("")
    
    Call DirectSound.SetCooperativeLevel(hwnd, DSSCL_PRIORITY)
    
    'Set sound path
    SoundPath = sound_path
    
    'Set default volume
    SndVolume = GameConfig.Sounds.SoundsVolume
    
    'Initialize DirectMusic
    Music = InitializedirectMusic(dX, hwnd)
    
    'Set music path
    MusicPath = music_path
    
    mActivated = True
    sActivated = True
    
    CurrentMusicFile = vbNullString
    
    'Set tempo to 0 and volume of music
    MusicTempo = 0
    Call Performance.SetMasterVolume(GameConfig.Sounds.MusicVolume)
    
    inited = True
    
    Initialize = True
Exit Function

ErrHandler:
End Function

''
' Creates and configures all DirectMusic objects.
'
' @param    dX          DirectX7 object to be used when creating the DirectSound and Directmusic objects.
' @param    hWnd        Handle to the window to be used by DirectMusic when playing midi files.
'
' @return   True if no errors occured, false otherwise.

Private Function InitializedirectMusic(ByRef dX As DirectX7, ByVal hwnd As Long) As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Initialize DM. Returns false if music isn't supported by HW
'***************************************************
On Error GoTo ErrHandler
    Set Loader = DirectX.DirectMusicLoaderCreate()
    
    Set Performance = dX.DirectMusicPerformanceCreate()
    Call Performance.Init(DirectSound, hwnd)
    Call Performance.SetMasterAutoDownload(True)        'Enable auto download of instruments
    
    'Set to port default, 1 channel group is enough for MIDIs
    Call Performance.SetPort(-1, 1)
    
    InitializedirectMusic = True
Exit Function

ErrHandler:
End Function

''
' Plays a new WAVE file.
'
' @param    FileName    The path to the file to be loaded. Must be a relative path from the default path set at initialization.
' @param    srcX        The X position of the sound source, in map coordinates. -1 if sound should not be altered by 3D alterations.
' @param    srcY        The Y position of the sound source, in map coordinates. -1 if sound should not be altered by 3D alterations.
' @param    LoopSound   The loop state for the sound.
'
' @return   The buffer index in which the sound is playing, or 0 in case of error.

Public Function PlayWave(ByVal FileName As String, Optional ByVal srcX As Byte = 0, Optional ByVal srcY As Byte = 0, Optional ByVal LoopSound As LoopStyle = LoopStyle.Default) As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 28/07/08
'Last Modified by: Franco Zeoli (Noich)
'Added support for 3D sound effects.
'***************************************************
On Error GoTo ErrHandler
    Dim bufferIndex As Long
    
    If Not SoundActivated Then Exit Function
    
    'Get the buffer index were wave was loaded
    bufferIndex = LoadWave(FileName, LoopSound)
    If bufferIndex = 0 Then Exit Function   'If an error ocurred abort
    
    With DSBuffers(bufferIndex)
        If .looping Then
            .buffer.Play DSBPLAY_LOOPING
        Else
            .buffer.Play DSBPLAY_DEFAULT
        End If
        
        'Apply volume
        Call .buffer.SetVolume(SndVolume)
        
        'Store position
        .x = srcX
        .y = srcY
        
        'Get standard frequency
        .normalFq = .buffer.GetFrequency()
    End With
    
    PlayWave = bufferIndex
    
    If sEffectsActivated Then
        If srcX <> 0 And srcY <> 0 Then
            Call Update3DSound(bufferIndex, 0, 0)
        End If
    End If
Exit Function

ErrHandler:
End Function

Private Sub ResetSoundValues()
'***************************************************
'Author: Torres Patricio (Pato)
'Last Modification: 03/04/10
'Reset the frequency, volume and pan.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    
    For I = 1 To NumSoundBuffers
        If Not DSBuffers(I).buffer Is Nothing Then
            With DSBuffers(I)
                Call .buffer.SetFrequency(.normalFq)
                Call .buffer.SetVolume(SndVolume)
                Call .buffer.SetPan(0)
            End With
        End If
    Next I
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ResetSoundValues de clsAudio.cls")
End Sub

Private Sub Update3DSound(ByVal bufferIndex As Long, ByVal deltaX As Integer, ByVal deltaY As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 05/09/09
'Last Modified by: Marco Vanotti (MarKoxX)
'Fixed Dopplers formula
'Refreshes the sound's arguments.
'Fixed the sndVolume formula
'***************************************************
On Error GoTo ErrHandler
  
    Dim linearDistanceOld As Single
    Dim linearDistanceNew As Single
    Dim deltaDistance As Single
    Dim distanceXOld As Long
    Dim distanceYOld As Long
    Dim distanceXNew As Long
    Dim distanceYNew As Long
    Dim perceivedFq As Long
    
    With DSBuffers(bufferIndex)
        distanceXOld = .x - lastPosX
        distanceYOld = .y - lastPosY
        
        distanceXNew = distanceXOld + deltaX
        distanceYNew = distanceYOld + deltaY
        
        linearDistanceOld = Sqr(distanceXOld * distanceXOld + distanceYOld * distanceYOld)
        linearDistanceNew = Sqr(distanceXNew * distanceXNew + distanceYNew * distanceYNew)
        
        deltaDistance = linearDistanceNew - linearDistanceOld
        
        'Update frequency emulating Doppler effect
        perceivedFq = .normalFq * (1 - deltaDistance / DELTA_FQ)
        If perceivedFq < DSBFREQUENCY_MIN Then perceivedFq = DSBFREQUENCY_MIN
        
        Call .buffer.SetFrequency(perceivedFq)
        
        'Set volumen amortiguation according to distance
        If linearDistanceNew > MAX_DISTANCE_TO_SOURCE Then
            Call .buffer.SetVolume(SndVolume + (DSBVOLUME_MIN - SndVolume))
        Else
            Call .buffer.SetVolume(SndVolume + (linearDistanceNew / MAX_DISTANCE_TO_SOURCE) * (DSBVOLUME_MIN - SndVolume))
        End If
        
        'Prevent division by zero
        If linearDistanceNew = 0 Then linearDistanceNew = 1
        
        'Set panning according to relative position of the source to the listener
        Call .buffer.SetPan((distanceXNew / linearDistanceNew) * DSBPAN_RIGHT)
    End With
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub Update3DSound de clsAudio.cls")
End Sub

''
' Updates 3D sounds based on the movement of the listener.
'
' @param    x   The new coordinate of the listener in the x axis (consider 0 as the furthest point to the left).
' @param    y   The new coordinate of the listener in the y axis (consider 0 as the furthest point to the front).
'
' @return   The buffer index in which the sound is playing, or 0 in case of error.

Public Sub MoveListener(ByVal x As Integer, ByVal y As Integer)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 28/07/08
'Last Modification by: Franco Zeoli (Noich)
'Moves the position of the listener updating all 3D sounds.
'***************************************************
On Error GoTo ErrHandler
  
    Dim I As Long
    Dim deltaX As Integer
    Dim deltaY As Integer
    
    If Not sEffectsActivated Then Exit Sub
    
    deltaX = x - lastPosX
    deltaY = y - lastPosY
    
    For I = 1 To NumSoundBuffers
        If Not DSBuffers(I).buffer Is Nothing Then
            If DSBuffers(I).buffer.GetStatus And DSBSTATUS_PLAYING Then
                If DSBuffers(I).x <> 0 And DSBuffers(I).y <> 0 Then
                    Call Update3DSound(I, deltaX, deltaY)
                End If
            End If
        End If
    Next I
    
    lastPosX = x
    lastPosY = y
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub MoveListener de clsAudio.cls")
End Sub

''
' Loads a new WAVE file.
'
' @param    FileName    The path to the file to be loaded. Must be a relative path from the default path set at initialization.
' @param    looping     The loop state for the sound.
'
' @return   The buffer index in which the sound is playing, or 0 in case of error.

Private Function LoadWave(ByVal FileName As String, ByVal looping As LoopStyle) As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 04/28/09
'Last Modification by: Marco Vanotti (MarKoxX)
'Loads a new wave into memory (if it's not already loaded) and returns
'the buffer index
'***************************************************
On Error GoTo ErrHandler
    Dim bufferDesc As DSBUFFERDESC
    Dim waveFormat As WAVEFORMATEX
    Dim I As Long
    
    FileName = UCase$(FileName)
    
    If Not FileExist(SoundPath & FileName, vbArchive) Then _
        Exit Function
    
    'Check if the buffer is in memory and not playing
    For I = 1 To NumSoundBuffers
        If DSBuffers(I).FileName = FileName Then
            If DSBuffers(I).buffer.GetStatus = 0 Or DSBuffers(I).buffer.GetStatus() = DSBSTATUS_BUFFERLOST Then
                'Found it!!! We just play this one :)
                LoadWave = I
                
                'Set looping if needed
                If looping <> LoopStyle.Default Then DSBuffers(I).looping = (looping = LoopStyle.Enabled)
                
                'Reset default sound frecuency to avoid issues.
                Call DSBuffers(I).buffer.SetFrequency(DSBuffers(I).normalFq)
                
                Exit Function
            End If
        End If
    Next I
    
    'Not in memory, search for an empty buffer
    For I = 1 To NumSoundBuffers
        If DSBuffers(I).buffer Is Nothing Then
            Exit For
        End If
    Next I
    
    'No empty buffers?? Search for one not being played and use that slot
    If I > NumSoundBuffers Then
        For I = 1 To NumSoundBuffers
            If DSBuffers(I).buffer.GetStatus() = DSBSTATUS_BUFFERLOST Or DSBuffers(I).buffer.GetStatus() = 0 Then
                Exit For
            End If
        Next I
    End If
    
    'Still no free buffers?? Get the first non-looping sound
    If I > NumSoundBuffers Then
        For I = 1 To NumSoundBuffers
            If Not (DSBuffers(I).buffer.GetStatus() And DSBSTATUS_LOOPING) Then
                Call DSBuffers(I).buffer.Stop
                Exit For
            End If
        Next I
    End If
    
    'If every sound is looping, just ignore new sound unless it's looping too (in which case we set it at the first slot by default)
    If I > NumSoundBuffers Then
        If Not looping Then Exit Function
        I = 1
    End If
    
    'Create new sound
    bufferDesc.lFlags = DSBCAPS_CTRLFREQUENCY Or DSBCAPS_CTRLPAN Or DSBCAPS_CTRLVOLUME Or DSBCAPS_STATIC
    
    waveFormat.nFormatTag = WAVE_FORMAT_PCM
    waveFormat.nChannels = 2
    waveFormat.lSamplesPerSec = 22050
    waveFormat.nBitsPerSample = 16
    waveFormat.nBlockAlign = waveFormat.nBitsPerSample / 8 * waveFormat.nChannels
    waveFormat.lAvgBytesPerSec = waveFormat.lSamplesPerSec * waveFormat.nBlockAlign
    
    With DSBuffers(I)
        Set .buffer = Nothing   'Get rid of any previous data
        
        .FileName = FileName
        .looping = (looping = LoopStyle.Enabled)
        
        Set .buffer = DirectSound.CreateSoundBufferFromFile(SoundPath & FileName, bufferDesc, waveFormat)
    End With
    
    LoadWave = I
Exit Function

ErrHandler:
End Function

''
' Stops a given sound or all of them.
'
' @param    bufferIndex     The index of the sound file to stop playing. If 0, all sounds are stopped.

Public Sub StopWave(Optional ByVal bufferIndex As Long = 0)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Stops the sound in the given buffer index, or every sound if
'index is 0
'***************************************************
On Error GoTo ErrHandler
  
    If bufferIndex > 0 And bufferIndex <= NumSoundBuffers Then
        If DSBuffers(bufferIndex).buffer.GetStatus() And DSBSTATUS_PLAYING Then
            Call DSBuffers(bufferIndex).buffer.Stop
        End If
    ElseIf bufferIndex = 0 Then
        Dim I As Long
        For I = 1 To NumSoundBuffers
            If Not DSBuffers(I).buffer Is Nothing Then
                If DSBuffers(I).buffer.GetStatus() <> 0 And DSBuffers(I).buffer.GetStatus() <> DSBSTATUS_BUFFERLOST Then
                    Call DSBuffers(I).buffer.Stop
                End If
            End If
        Next I
    End If
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub StopWave de clsAudio.cls")
End Sub

''
' Retrieves wether there are sounds currentyl playing or not.
'
' @return   true if there is at least one sound playing, false otherwise.

Public Property Get PlayingSound() As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Returns true if there is at least one sound playing
'***************************************************
    Dim I As Long
    
    For I = 1 To NumSoundBuffers
        If Not DSBuffers(I).buffer Is Nothing Then
            If DSBuffers(I).buffer.GetStatus() And DSBSTATUS_PLAYING Then
                PlayingSound = True
                Exit Property
            End If
        End If
    Next I
End Property

''
' Sets the volume of sound.
'
' @param    Volume  New value to be set, in percentage (0 to 100).

Public Property Let SoundVolume(ByVal Volume As Byte)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Sets the sound's volume as a percentage
'***************************************************
    Dim I As Long
    
    If Volume > 100 Then Exit Property
    
    'Take percentage to actual value
    SndVolume = Volume * (DSBVOLUME_MAX - DSBVOLUME_MIN) / 100 + DSBVOLUME_MIN
    
    For I = 1 To NumSoundBuffers
        If Not DSBuffers(I).buffer Is Nothing Then
            If DSBuffers(I).buffer.GetStatus And DSBSTATUS_PLAYING Then
                Call DSBuffers(I).buffer.SetVolume(SndVolume)
            End If
        End If
    Next I
End Property

''
' Gets the volume of sound.
'
' @return   The current sound volume in percentage.

Public Property Get SoundVolume() As Byte
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Sets the music's volume as a percentage
'***************************************************
    SoundVolume = CByte((SndVolume - DSBVOLUME_MIN) * 100 / (DSBVOLUME_MAX - DSBVOLUME_MIN))
End Property

''
' Plays a new MIDI file.
'
' @param    file    The path to the file to be loaded. Must be a relative path from the default path set at initialization.
' @param    Loops   Number of times to loop sound. For eternal loops set it to -1.
'
' @return   True if file was properly loaded and started playing, False otherwise.

Public Function PlayMIDI(Optional ByVal File As String = "", Optional ByVal Loops As Long = 0, Optional ByVal NoTimer As Byte = 0) As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Loads a midi and start to play it
'13/07/2016: Anagrama - Ahora no reproduce si se esta reproduciendo el mismo MIDI.
'14/07/2016: Anagrama - Ahora si asi se lo indica crea un timer para solicitar nueva musica al finalizar la actual.
'***************************************************
On Error GoTo ErrHandler
    If LenB(File) > 0 Then
        If CurrentMusicFile = File Then
            PlayMIDI = True
            If MyTimerId > 1 Then Exit Function
        Else
            CurrentMusicFile = File
        End If
    End If
    
    LastPlayMP3 = False
    
    If Not MusicActivated Then Exit Function
    
    If Not Music Then Exit Function
    
    If PlayingMusic Then StopMidi
    
    If LenB(File) > 0 Then
        If Not LoadMidi(File) Then Exit Function
    Else
        'Make sure we have a loaded segment
        If Segment Is Nothing Then Exit Function
    End If
    
    MusicMP3Stop

    'Play it
    Call Segment.SetRepeats(Loops)
    
    Set SegState = Performance.PlaySegment(Segment, 0, 0)
    
    PlayMIDI = True
    
    If MyTimerId > 1 Then Call KillTimer(0, MyTimerId)
    
    If NoTimer = 0 Then
        MyTimerId = SetTimer(0, 0, Segment.GetLength, AddressOf RequestNewAudio)
    End If
    
Exit Function

ErrHandler:
End Function

''
' Loads a new MIDI file.
'
' @param    file    The path to the file to be loaded. Must be a relative path from the default path set at initialization.
'
' @return   True if file was properly loaded and started playing, False otherwise.

Private Function LoadMidi(ByVal File As String) As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Loads a midi to memory
'***************************************************
On Error GoTo ErrHandler
    If Not FileExist(MusicPath & File, vbArchive) Then Exit Function
    
    Call StopMidi
    
    'Destroy old object
    Set Segment = Nothing
    
    Set Segment = Loader.LoadSegment(MusicPath & File)
    
    If Segment Is Nothing Then
        Exit Function
    End If
    
    Call Segment.SetStandardMidiFile
    
    LoadMidi = True
Exit Function

ErrHandler:
End Function

''
' Stops playing the currently loaded MIDI file.

Public Sub StopMidi()
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Stops playing a midi
'***************************************************
On Error GoTo ErrHandler
    If PlayingMusic Then
        Call Performance.Stop(Segment, SegState, 0, 0)
    End If
Exit Sub

ErrHandler:
End Sub

''
' Sets the music's tempo.
'
' @param    Tempo   New Tempo value. Must be in the range of 0.25 to 2.0

Public Property Let MusicTempo(ByVal Tempo As Single)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Sets the music's tempo
'***************************************************
    If Not Music Then Exit Property
    
    If Tempo < 0.25 Or Tempo > 2# Then Exit Property
    
    Call Performance.SetMasterTempo(Tempo)
End Property

''
' Sets the music's volume.
'
' @param    Volume  Percentage to wich to set the music volume.

Public Property Let MusicVolume(ByVal Volume As Long)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Sets the music's volume as a percentage
'***************************************************
    If Not Music Then Exit Property
    
    If Volume < 0 Or Volume > 100 Then Exit Property
    
    ' Volume ranges from -10000 to 10000
    ' Call Performance.SetMasterVolume(Volume * 200 - 10000)
    Call MusicMP3VolumeSet(Volume * 40 - 4000)
    
End Property

''
' Gets the music's tempo.
'
' @return   Current music'tempo.

Public Property Get MusicTempo() As Single
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Returns the music's tempo
'***************************************************
    If Not Music Then Exit Property
    
    MusicTempo = Performance.GetMasterTempo()
End Property

''
' Gets the music's volume.
'
' @return   Current music's volume as a percentage.

Public Property Get MusicVolume() As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Returns the music's volume as a percentage
'***************************************************
    If Not Music Then Exit Property
    
    MusicVolume = (Performance.GetMasterVolume() + 10000) / 200
End Property

''
' Checks wether there is music currently playing.
'
' @return   True if there is a MIDI playing, false otherwise.

Public Property Get PlayingMusic() As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Returns True if a midi is being played
'***************************************************
    If Not Music Or Segment Is Nothing Then Exit Property
    
    PlayingMusic = Performance.IsPlaying(Segment, SegState)
End Property

''
' Retrieves the music's length.
'
' @return   Current music's length.

Public Property Get MusicLenght() As Long
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 16/03/04
'Returns the lenght of the current midi
'***************************************************
    If Not Music Then Exit Property
    
    MusicLenght = Segment.GetLength()
End Property

''
' Destroy the MP3 objects.
'
' @return   True If the objects were destroy.

Public Function MusicMP3Empty() As Boolean
'**************************************
'* Created by: Fredrik Alexandersson  *
'* Modify Date: 20/5/2003             *
'**************************************
    On Error GoTo ErrorHandl
    
    If ObjPtr(IMC) > 0 Then
        Call MusicMP3Stop
    End If
    
    Set IBA = Nothing
    Set IME = Nothing
    Set IMPos = Nothing
    Set IMC = Nothing
    
    MusicMP3Empty = True
    Exit Function

ErrorHandl:
    MusicMP3Empty = False
    End
End Function

''
' Loads a new MP3 file.
'
' @param    FilePath    The path to the file to be loaded.
' @return   True    If file was properly loaded and started playing, False otherwise.

Public Function MusicMP3Load(ByVal filePath As String, Optional ByVal Volume As Long = 0, Optional ByVal Balance As Long = 0) As Boolean '**** Loads a MP3 *****
'**************************************
'* Created by: Fredrik Alexandersson  *
'* Modify Date: 20/5/2003             *
'**************************************
    On Error GoTo ErrorHandl
    
    If Not FileExist(filePath, vbArchive) Then Exit Function
    
    If Not MusicMP3Empty() = True Then GoTo ErrorHandl
    
    Set IMC = New FilgraphManager
    Call IMC.RenderFile(filePath)
    
    Set IBA = IMC

    If Volume > 0 Then Volume = 0
    If Volume < -4000 Then Volume = -4000

    IBA.Volume = Volume
    
    If Balance > 5000 Then Balance = 5000
    If Balance < -5000 Then Balance = -5000
    
    IBA.Balance = Balance
    
    Set IME = IMC
    
    Set IMPos = IMC
    If ObjPtr(IMPos) Then IMPos.Rate = 1#
    IMPos.currentPosition = 0
    
    MusicMP3Load = True
    Exit Function

ErrorHandl:
    MusicMP3Load = False
End Function

''
' Plays a new MP3 file.
'
' @param    FilePath    The path to the file to be loaded. If the path is null then play the loaded MP3.
'
' @return   True    If file was properly loaded and started playing, False otherwise.

Public Function MusicMP3Play(Optional ByVal filePath As String = "", Optional ByVal NoTimer As Byte = 0) As Boolean
'**************************************
'* Created by: Fredrik Alexandersson  *
'* Modify Date: 20/5/2003             *
'13/07/2016: Anagrama - Ahora no reproduce si se esta reproduciendo el mismo MP3.
'14/07/2016: Anagrama - Ahora si asi se lo indica crea un timer para solicitar nueva musica al finalizar la actual.
'**************************************
    On Error GoTo ErrorHandl
    
    If LenB(filePath) > 0 Then
        If CurrentMusicFile = filePath Then
            MusicMP3Play = True
            If MyTimerId > 1 Then Exit Function
        Else
            CurrentMusicFile = filePath
        End If
    End If
    
    LastPlayMP3 = True
    
    If Not MusicActivated Then Exit Function
    
    If Not Music Then Exit Function
    
    If LenB(filePath) > 0 Then
        If Not MusicMP3Load(filePath, Audio.MusicVolume) Then Exit Function
    Else
        If IMC Is Nothing Then Exit Function
    End If
    
    StopMidi
    Call IMC.Run
    
    MusicMP3Play = True

    If MyTimerId > 1 Then Call KillTimer(0, MyTimerId)
    
    If NoTimer = 0 Then
        MyTimerId = SetTimer(0, 0, GetMediaLength(filePath), AddressOf RequestNewAudio)
    End If
    
    Exit Function

ErrorHandl:
    MusicMP3Play = False
End Function

''
' Check if the song need looping.

Public Sub MusicMP3GetLoop()
    On Error GoTo ErrorHandl
    
    If IMPos.StopTime = IMPos.currentPosition Then
        MusicMP3Stop
        MusicMP3Play
    End If
ErrorHandl:
End Sub

''
' Stop a the current MP3 file.
'
' @return   True    If file was properly stop, False otherwise.

Public Function MusicMP3Stop() As Boolean
'**************************************
'* Created by: Fredrik Alexandersson  *
'* Modify Date: 20/5/2003             *
'**************************************
    On Error GoTo ErrorHandl
    
    IMC.Stop
    IMPos.currentPosition = 0
    
    MusicMP3Stop = True
    Exit Function

ErrorHandl:
    MusicMP3Stop = False
End Function

''
' Pause a the current MP3 file.
'
' @return   True    If file was properly pause, False otherwise.

Public Function MusicMP3Pause() As Boolean
'***************************************************
' Created by: Juan Martín Sotuyo Dodero
' Modify Date: 25/6/2004
'***************************************************
    On Error GoTo ErrorHandl
    
    Call IMC.Pause
    
    MusicMP3Pause = True
    Exit Function

ErrorHandl:
    MusicMP3Pause = False
End Function

''
' Set the volume to the current MP3.
'
' @param    Volume The new volume to the current MP3.
' @return   True    If the volume was properly change, False otherwise.

Public Function MusicMP3VolumeSet(ByVal Volume As Long) As Boolean
'**************************************
'* Created by: Fredrik Alexandersson  *
'* Modify Date: 20/5/2003             *
'**************************************
    On Error GoTo ErrorHandl
    
    If Volume > 0 Then Volume = 0
    If Volume < -4000 Then Volume = -4000
    
    IBA.Volume = Volume

    MusicMP3VolumeSet = True
    Exit Function

ErrorHandl:
    MusicMP3VolumeSet = False
End Function

''
' Retrieves wether music is activated or not.
'
' @return   True if music is activated, false otherwise.

Public Property Get MusicActivated() As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/03/07
'Retrieves wether the music is activated or not
'***************************************************
    MusicActivated = mActivated
End Property

''
' Sets wether music is activated or not.
'
' @param    nValue  True if music should be activated, false otherwise.

Public Property Let MusicActivated(ByVal nValue As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/03/07
'Sets wether the music is activated or not
'***************************************************
    If mActivated = nValue Then Exit Property
    
    mActivated = nValue
    
    If nValue Then
        If LastPlayMP3 Then
            Call MusicMP3Play(CurrentMusicFile)
        Else
            Call PlayMIDI(CurrentMusicFile)
        End If
    Else
        If LastPlayMP3 Then
            Call MusicMP3Stop
        Else
            Call StopMidi
        End If
    End If
End Property

''
' Retrieves wether sound is activated or not.
'
' @return   True if sound is activated, false otherwise.

Public Property Get SoundActivated() As Boolean
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/03/07
'Retrieves wether the sound is activated or not
'***************************************************
    SoundActivated = sActivated
End Property

''
' Sets wether sound is activated or not.
'
' @param    nValue  True if sound should be activated, false otherwise.

Public Property Let SoundActivated(ByVal nValue As Boolean)
'***************************************************
'Author: Juan Martín Sotuyo Dodero (Maraxus)
'Last Modification: 03/03/07
'Sets wether the sound is activated or not
'***************************************************
    If sActivated = nValue Then Exit Property
    
    sActivated = nValue
    
    If Not nValue Then
        Call StopWave
    End If
End Property

''
' Sets wether sound effects are activated or not.
'
' @param nValue True if sound effects should be activated, false otherwise.

Public Property Let SoundEffectsActivated(ByVal nValue As Boolean)
'***************************************************
'Author: Franco Zeoli (Noich)
'Last Modification: 03/04/10
'Sets wether the sound effects are activated or not
'03/04/10 - Pato: If sound effects are disable, then reset the frequency, volume and pan.
'***************************************************
    sEffectsActivated = nValue
    
    If Not nValue Then
        Call ResetSoundValues
    End If
End Property

''
' Retrieves wether sound effects are activated or not.
'
' @return   True if sound effects are activated, false otherwise.

Public Property Get SoundEffectsActivated() As Boolean
'***************************************************
'Author: Franco Zeoli (Noich)
'Last Modification: 28/07/08
'Retrieves wether the sound effects are activated or not
'***************************************************
    SoundEffectsActivated = sEffectsActivated
End Property

Public Property Let TimerId(ByVal nValue As Long)
'***************************************************
'Author: Anagrama
'Last Modification: 13/07/2016
'Otorga un nuevo valor al ID del timer.
'***************************************************
    MyTimerId = nValue
End Property

Public Property Get TimerId() As Long
'***************************************************
'Author: Anagrama
'Last Modification: 13/07/2016
'Devuelve el ID del timer utilizado para solicitar una nueva pista al finalizar la actual.
'***************************************************
    TimerId = MyTimerId
End Property

Public Property Let MusicFile(ByVal nValue As String)
'***************************************************
'Author: Anagrama
'Last Modification: 13/07/2016
'Otorga un nuevo valor para el archivo que esta siendo reproducido actualmente.
'***************************************************
    CurrentMusicFile = nValue
End Property

Public Property Get MusicFile() As String
'***************************************************
'Author: Anagrama
'Last Modification: 13/07/2016
'Devuelve el archivo siendo reproducido actualmente.
'***************************************************
    MusicFile = CurrentMusicFile
End Property

Private Function GetMediaLength(ByVal FileName As String) As Long
'***************************************************
'Author: Anagrama
'Last Modification: 13/07/2016
'Devuelve la duracion en milesimas del archivo de audio.
'***************************************************
On Error GoTo ErrHandler
  

Dim MediaLength As Long
Dim RetString As String * 256
Dim CommandString As String

'open the media file
CommandString = "Open """ & FileName & """ alias MediaFile"
mciSendString CommandString, vbNullString, 0, 0&

'get the media file length
CommandString = "Set MediaFile time format milliseconds"
mciSendString CommandString, vbNullString, 0, 0&
CommandString = "Status MediaFile length"
mciSendString CommandString, RetString, Len(RetString), 0&
GetMediaLength = Val(RetString)

'close the media file
CommandString = "Close MediaFile"
mciSendString CommandString, vbNullString, 0, 0&

  
  Exit Function
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Function GetMediaLength de clsAudio.cls")
End Function

Public Sub ShowLength()
On Error GoTo ErrHandler
  
    Debug.Print Segment.GetLength
  
  Exit Sub
  
ErrHandler:
  Call LogError("Error" & Err.Number & "(" & Err.Description & ") en Sub ShowLength de clsAudio.cls")
End Sub
