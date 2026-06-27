'=============================================================================
' Portfolio Demonstration Script
'
' This script has been fully anonymized for educational and portfolio purposes. 
' All confidential business logic, client identifiers, organizational paths, 
' stakeholder email addresses, and proprietary implementation details have 
' been completely generalized or replaced with generic examples.
'=============================================================================

Function FilterInputReport()
    Dim oExcel, oWB, oWS, oFilteredWS
    Dim oRefWB, oRefWS
    Dim i, lastRow, newRow
    Dim pOwnerGroup, statusField, operationalSeg, regionalDept
    Dim isOwnerValid, isStatusValid, isSegmentValid, isDeptValid
    Dim dictReference, recordID

    Set oExcel = CreateObject("Excel.Application")  
    oExcel.Visible = False  
    oExcel.DisplayAlerts = False  
  
    '=========================================================================  
    ' STEP 1 - Load Master Reference Database into Optimization Dictionary  
    '=========================================================================  
    Set dictReference = CreateObject("Scripting.Dictionary")  
    dictReference.CompareMode = 1 ' Case-insensitive comparison
  
    ' Open reference data sheet using generalized corporate paths
    Set oRefWB = oExcel.Workbooks.Open("C:\Automation\Data\Reconciliation\Input\ReferenceData.xlsx")  
    Set oRefWS = oRefWB.Sheets("Master_Registry")  
  
    Dim refLastRow  
    refLastRow = oRefWS.Cells(oRefWS.Rows.Count, 7).End(-4162).Row ' Column G = 7
  
    For i = 2 To refLastRow  
        recordID = Trim(CStr(oRefWS.Cells(i, 7).Value))  
        If recordID <> "" Then  
            If Not dictReference.Exists(recordID) Then  
                dictReference.Add recordID, 1  
            End If  
        End If  
    Next  
  
    oRefWB.Close False  
    Set oRefWS = Nothing  
    Set oRefWB = Nothing  
  
    '=========================================================================  
    ' STEP 2 - Filter Incoming Transactional Dataset  
    '=========================================================================  
    Set oWB = oExcel.Workbooks.Open("C:\Automation\Data\Reconciliation\Input\InputReport.xlsx")  
    Set oWS = oWB.Sheets("Transaction_Data")  
  
    ' Clear active runtime UI filters if present
    If oWS.AutoFilterMode Then  
        oWS.AutoFilterMode = False  
    End If  
  
    ' Clean existing staging tabs from working cache to avoid duplication
    Dim oSht  
    For Each oSht In oWB.Sheets  
        If oSht.Name = "FilteredData" Then  
            oSht.Delete  
            Exit For  
        End If  
    Next  
  
    ' Generate empty staging environment sheet
    Set oFilteredWS = oWB.Sheets.Add()  
    oFilteredWS.Name = "FilteredData"  
  
    ' Mirror baseline headers to staging row 
    oWS.Rows(1).Copy oFilteredWS.Rows(1)  
  
    lastRow = oWS.Cells(oWS.Rows.Count, 1).End(-4162).Row  
    newRow = 2  
  
    ' Evaluate individual transactional data rows via configurable generic limits
    For i = 2 To lastRow  
        pOwnerGroup  = Trim(CStr(oWS.Cells(i, 25).Value)) ' Column Y = 25  
        statusField  = Trim(CStr(oWS.Cells(i, 12).Value)) ' Column L = 12  
        operationalSeg = Trim(CStr(oWS.Cells(i, 5).Value))  ' Column E = 5  
        regionalDept   = Trim(CStr(oWS.Cells(i, 6).Value))  ' Column F = 6  
      
        ' Business Rule Area 1: Filter Evaluation for Assignment Owner Groups
        isOwnerValid = (InStr(1, pOwnerGroup, "DEPT_GROUP_A") > 0 Or _  
                        InStr(1, pOwnerGroup, "DEPT_GROUP_B") > 0 Or _  
                        InStr(1, pOwnerGroup, "DEPT_GROUP_C") > 0 Or _  
                        InStr(1, pOwnerGroup, "DEPT_GROUP_D") > 0 Or _  
                        InStr(1, pOwnerGroup, "SYS_ADMIN") > 0 Or _  
                        pOwnerGroup = "")  
      
        ' Business Rule Area 2: Isolate Valid Asset Transaction States
        isStatusValid = (statusField = "Completed" Or statusField = "Processed")  
      
        ' Business Rule Area 3: Segment Group Constraints
        isSegmentValid = (operationalSeg = "Enterprise_Tier_1" Or _  
                          operationalSeg = "Enterprise_Tier_2")  
      
        ' Business Rule Area 4: Department Mapping Constraints
        isDeptValid = (regionalDept = "Hardware_Desktop" Or _  
                       regionalDept = "Hardware_Notebook" Or _  
                       regionalDept = "Hardware_Workstation")  
      
        ' Stage elements matching combined filter matrices
        If isOwnerValid And isStatusValid And isSegmentValid And isDeptValid Then  
            oFilteredWS.Rows(newRow).Value = oWS.Rows(i).Value  
            newRow = newRow + 1  
        End If  
    Next  
  
    '=========================================================================  
    ' STEP 3 - Identify Missing Records and Exceptions  
    '=========================================================================  
    Dim oOutWB, oOutWS  
    Dim outRow, targetLookupKey  
  
    Set oOutWB = oExcel.Workbooks.Open("C:\Automation\Data\Reconciliation\Output\OutputReport.xlsx")  
    Set oOutWS = oOutWB.Sheets(1)  
  
    ' Copy structural headers over to OutputReport manifest  
    oFilteredWS.Rows(1).Copy oOutWS.Rows(1)  
    outRow = 2  
  
    Dim filteredLastRow  
    filteredLastRow = newRow - 1  
  
    ' Cross-Reference local cache arrays using fast O(1) Dictionary lookups
    For i = 2 To filteredLastRow  
        targetLookupKey = Trim(CStr(oFilteredWS.Cells(i, 20).Value)) ' Column T = 20  
      
        If targetLookupKey <> "" Then  
            If Not dictReference.Exists(targetLookupKey) Then  
                ' Identifier absent from reference data - flag anomaly to final spreadsheet  
                oOutWS.Rows(outRow).Value = oFilteredWS.Rows(i).Value  
                outRow = outRow + 1  
            End If  
        End If  
    Next  
  
    ' Save changes and safely sever active file references
    oWB.Save  
    oWB.Close False  
  
    oOutWB.Save  
    oOutWB.Close False  
  
    oExcel.Quit  
  
    Set oFilteredWS = Nothing  
    Set oWS = Nothing  
    Set oWB = Nothing  
    Set oOutWS = Nothing  
    Set oOutWB = Nothing  
    Set dictReference = Nothing  
    Set oExcel = Nothing  
  
    ' Return execution summary metric string directly back to RPA runner process
    FilterInputReport = CStr(outRow - 2) & " data discrepancies identified during reconciliation."  
End Function
