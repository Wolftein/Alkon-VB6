Attribute VB_Name = "modMessages"
Option Explicit

Public Enum eMessageId
    None = 0
    Spell_Hits_Npc = 1
    Char_Killed_By_User = 2
    Char_Hit = 3
    Cant_Quit_Paralized = 4
    Guild_User_Already_Invitated = 5
End Enum


Public Enum eMessageParameterType
    Number = 0
    text = 1
End Enum


Public MessageManager As New clsMessageManager
