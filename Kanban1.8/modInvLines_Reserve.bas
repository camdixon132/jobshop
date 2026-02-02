Attribute VB_Name = "modInvLines_Reserve"
Option Explicit

'==========================================================
' Inventory Master (tblInvMaster) - allocation/derived helpers
'
' This module is kept as a compatibility wrapper so existing buttons/macros
' that reference "Reserve" don't break.
'
' The real work now happens in:
'   modInvLines_Core.InvLines_RecalcAvailableAll
'==========================================================

Public Sub InvLines_EnsureReservedColumns()
    'No-op: tblInvMaster schema is enforced in modInvLines_Schema.
End Sub

'Legacy name retained; now rebuilds Allocated/Available/OnHand via InvLines_RecalcAvailableAll.
Public Sub InvLines_RecalcReservedFIFO()
    modInvLines_Core.InvLines_RecalcAvailableAll
End Sub

Public Function InvLines_GetTable(Optional ByVal requireExists As Boolean = True) As ListObject
    Set InvLines_GetTable = modInvLines_Schema.InvLines_GetTable(requireExists)
End Function
