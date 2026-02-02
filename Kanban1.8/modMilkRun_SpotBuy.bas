Attribute VB_Name = "modMilkRun_SpotBuy"
Option Explicit

'Helper: accept either new or legacy column headers
Private Function MR_SB_ColIndexAny(ByVal loAny As ListObject, ByVal primaryName As String, Optional ByVal altName As String = "") As Long
    On Error GoTo TryAlt
    MR_SB_ColIndexAny = loAny.ListColumns(primaryName).Index
    Exit Function
TryAlt:
    If altName <> "" Then
        Err.Clear
        On Error GoTo ErrHandler
        MR_SB_ColIndexAny = loAny.ListColumns(altName).Index
        Exit Function
    End If
ErrHandler:
    Err.Raise vbObjectError + 721, , "Missing column '" & primaryName & IIf(altName <> "", " / " & altName, "") & "' in table '" & loAny.name & "'."
End Function


'Adds a Milk_Run queue row that is NOT backed by allocations/releases.
'Used for Spot Buy work orders, and for an explicit UNALLOCATED override.
Public Sub MilkRun_QueueSpotBuy(ByVal woNum As String, ByVal toolNo As String, ByVal qtyToQueue As Double, ByVal notes As String, Optional ByVal sourceTag As String = "SPOT")
    Dim loMilk As ListObject
    Dim lr As ListRow

    Dim cStatus As Long, cQueue As Long, cCommit As Long
    Dim cSource As Long, cRelID As Long, cTool As Long, cWO As Long, cQty As Long, cNotes As Long

    If qtyToQueue <= 0# Then Exit Sub

    Set loMilk = FS_GetTableOrError("Milk_Run", "tblMilkRun")
    If loMilk Is Nothing Then Exit Sub

    Set lr = loMilk.ListRows.Add

    cStatus = FS_ColIndex(loMilk, "Status")
    cQueue = FS_ColIndex(loMilk, "Queued Timestamp")
    cCommit = FS_ColIndex(loMilk, "Committed Timestamp")
    cSource = FS_ColIndex(loMilk, "Source")
    cRelID = FS_ColIndex(loMilk, "Release ID")
    cTool = FS_ColIndex(loMilk, "Tool")
    cWO = MR_SB_ColIndexAny(loMilk, "WO", "WO")
    cQty = FS_ColIndex(loMilk, "Qty")
    cNotes = FS_ColIndexSafe(loMilk, "Notes")

    lr.Range.Cells(1, cStatus).value = "Queued"
    lr.Range.Cells(1, cQueue).value = VBA.Now
    lr.Range.Cells(1, cCommit).value = vbNullString
    lr.Range.Cells(1, cSource).value = sourceTag
    lr.Range.Cells(1, cRelID).value = vbNullString
    lr.Range.Cells(1, cTool).value = toolNo
    lr.Range.Cells(1, cWO).value = woNum
    lr.Range.Cells(1, cQty).value = qtyToQueue
    If cNotes > 0 Then lr.Range.Cells(1, cNotes).value = notes
End Sub
