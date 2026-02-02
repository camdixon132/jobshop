Attribute VB_Name = "modInvLines_Backfill"
Option Explicit

'==========================================================
' OBSOLETE
'
' The old "backfill" approach depended on a separate summary inventory table.
' Per current design, tblInvMaster is the only inventory table and is the source
' of truth. There is nothing to backfill.
'
' This module is intentionally kept as NO-OP stubs so any old buttons/macros
' won't throw "Sub or Function not defined".
'==========================================================

Public Sub InvLines_BackfillMissingFromSummary()
    'No-op (obsolete)
End Sub

Public Sub InvLines_BackfillToolIfNeeded(ByVal toolNo As String)
    'No-op (obsolete)
End Sub

Public Function InvLines_GetTable(Optional ByVal requireExists As Boolean = True) As ListObject
    Set InvLines_GetTable = modInvLines_Schema.InvLines_GetTable(requireExists)
End Function
