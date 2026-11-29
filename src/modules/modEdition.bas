Attribute VB_Name = "modEdition"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modEdition
'  Which edition of XL Edge this file is, and where (if anywhere) it gets
'  updates from.
'
'  This file holds the Main edition's values. tools\build.py replaces the three
'  constants below when it builds another edition (from that edition's
'  edition.json), so the rest of the code never needs to know which edition it
'  is part of -- it asks here.
' ============================================================================

' "Main" for the public edition; another edition's build writes its own name.
Public Const XLEDGE_EDITION As String = "Main"

' True only for an edition that updates itself from a public release feed.
' An edition with updates switched off never touches the network for them.
Public Const UPDATES_ENABLED As Boolean = True

' The edition's file name without version or extension ("XL Edge" for
' "XL Edge.xlam" and "XL Edge 2.42.xlam"). Used to recognise an older copy of
' the same edition that predates modEdition (2.41 and earlier).
Public Const FILE_STEM As String = "XL Edge"

' The GitHub repository whose releases this edition updates from.
Public Const UPDATE_REPO As String = "wfphillips128/xl-edge-excel-addin"

Public Function EditionName() As String
    EditionName = XLEDGE_EDITION
End Function

Public Function UpdatesEnabled() As Boolean
    UpdatesEnabled = UPDATES_ENABLED
End Function
