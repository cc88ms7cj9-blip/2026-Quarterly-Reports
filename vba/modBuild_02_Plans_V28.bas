Option Explicit

'=========================================================
' modBuild_02_Plans_V28
'
' Inputs:
'   tHoldings   (04_Holdings_Master)
'   YC_Perf     (05_YCharts)
'   tblYC_Order (YC_Order)
'   tPlanKey    (01A_PlanKey) optional
'
' Output:
'   t02_Plans   (02_Plans)
'
' Compile-safe:
'   - no Dim declarations inside loops
'   - no duplicate declarations
'=========================================================

Public Sub Build_02_Plans_V28()

    Dim wb As Workbook
    Dim loOut As ListObject, loHold As ListObject, loYC As ListObject, loOrd As ListObject, loPK As ListObject
    Dim priorCalc As XlCalculation

    Dim hArr As Variant, yArr As Variant, oArr As Variant
    Dim nHold As Long, outCols As Long

    Dim hMap As Object, yMap As Object, outMap As Object, oMap As Object

    Dim hPlan As Long, hMV As Long, hTick As Long, hClean As Long, hDisp As Long, hRK As Long, hAsOf As Long

    Dim oAsOf As Long, oPlan As Long, oOff As Long, oRK As Long
    Dim oClean As Long, oDisp As Long, oTicker As Long, oMV As Long
    Dim oPlanAssets As Long, oPctPlan As Long, oPctTotal As Long
    Dim oBC As Long, oBA As Long, oCat As Long, oOrder As Long
    Dim oIdxBench As Long, oIdxSym As Long

    Dim oER As Long, oRet1 As Long, oRet3 As Long, oRet5 As Long, oRet10 As Long, oStd5 As Long
    Dim oR1 As Long, oR3 As Long, oR5 As Long, oR10 As Long
    Dim oIR1 As Long, oIR3 As Long, oIR5 As Long, oIR10 As Long, oIStd As Long
    Dim oCA1 As Long, oCA3 As Long, oCA5 As Long, oCA10 As Long

    Dim yName As Long, yTicker As Long, yBC As Long, yBA As Long, yCat As Long
    Dim yPlanAssets As Long, yPctPlan As Long
    Dim yER As Long, yRet1 As Long, yRet3 As Long, yRet5 As Long, yRet10 As Long, yStd5 As Long
    Dim yR1 As Long, yR3 As Long, yR5 As Long, yR10 As Long
    Dim yIdxBench As Long, yIdxSym As Long
    Dim yIR1 As Long, yIR3 As Long, yIR5 As Long, yIR10 As Long, yIStd As Long
    Dim yCA1 As Long, yCA3 As Long, yCA5 As Long, yCA10 As Long

    Dim dictPlan As Object, dictPlanTot As Object, dictY As Object, dictOrd As Object
    Dim pkArr As Variant, pkMap As Object, pkPlan As Long, pkName As Long
    Dim asOfFallback As Variant

    Dim oBroad As Long, oAsset As Long, oC As Long, oO As Long

    Dim outArr As Variant

    Dim i As Long, r As Long

    Dim p As String
    Dim pID As String
    Dim mv As Double
    Dim tk As String

    Dim bcS As String, baS As String, catS As String
    Dim ordN As Long
    Dim k0 As String

    Dim planID As String
    Dim mvHold As Double
    Dim tkHold As String
    Dim cleanNm As String
    Dim dispNm As String
    Dim rkVal As String

    Dim planTot As Double
    Dim yRow As Long

    Dim bc As String, ba As String, cat As String, idxSym As String

    Dim tdCat As String, tdOrd As Long
    Dim svBroad As String, svAsset As String, svCat As String, svOrd As Long
    Dim ordFinal As Long

    Dim grandTot As Double

    Set wb = ThisWorkbook

    Set loOut = V28_FindTable(wb, "t02_Plans", "t02Plans")
    Set loHold = V28_FindTable(wb, "tHoldings", "t04_HoldingsMaster", "t04_Holdings_Master")
    Set loYC = V28_FindTable(wb, "YC_Perf")
    Set loOrd = V28_FindTable(wb, "tblYC_Order")
    Set loPK = V28_FindTable(wb, "tPlanKey")

    If loOut Is Nothing Then MsgBox "Missing table t02_Plans.", vbCritical: Exit Sub
    If loHold Is Nothing Then MsgBox "Missing table tHoldings.", vbCritical: Exit Sub
    If loYC Is Nothing Then MsgBox "Missing table YC_Perf.", vbCritical: Exit Sub
    If loOrd Is Nothing Then MsgBox "Missing table tblYC_Order.", vbCritical: Exit Sub

    If loHold.DataBodyRange Is Nothing Then MsgBox "tHoldings has no rows.", vbExclamation: Exit Sub
    If loYC.DataBodyRange Is Nothing Then MsgBox "YC_Perf has no rows.", vbExclamation: Exit Sub
    If loOrd.DataBodyRange Is Nothing Then MsgBox "tblYC_Order has no rows.", vbExclamation: Exit Sub

    priorCalc = Application.Calculation

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    V28_ClearFilters loOut

    '========================
    ' Read arrays
    '========================
    hArr = loHold.DataBodyRange.Value2
    yArr = loYC.DataBodyRange.Value2
    oArr = loOrd.DataBodyRange.Value2

    nHold = UBound(hArr, 1)
    outCols = loOut.ListColumns.Count

    '========================
    ' Header maps
    '========================
    Set hMap = V28_HeaderMap(loHold)
    Set yMap = V28_HeaderMap(loYC)
    Set outMap = V28_HeaderMap(loOut)
    Set oMap = V28_HeaderMap(loOrd)

    '========================
    ' Holdings columns
    '========================
    hPlan = V28_HIdx(hMap, "planid")
    hMV = V28_HIdx(hMap, "marketvalue")
    hTick = V28_HIdx(hMap, "ticker")
    hClean = V28_HIdx(hMap, "fundnameclean")
    hDisp = V28_HIdx(hMap, "fundnamedisplay")
    hRK = V28_HIdx(hMap, "recordkeeperid")
    hAsOf = V28_FirstNonZero(V28_HIdx(hMap, "asof"), V28_HIdx(hMap, "asofdate"), V28_HIdx(hMap, "asofdat"))

    If hPlan = 0 Or hMV = 0 Or hClean = 0 Then
        Err.Raise vbObjectError + 1, "Build_02_Plans_V28", "tHoldings must include PlanID, MarketValue, FundName_Clean."
    End If

    '========================
    ' Output columns (match your workbook)
    '========================
    oAsOf = V28_FirstNonZero(V28_HIdx(outMap, "asof"), V28_HIdx(outMap, "asofdate"))
    oPlan = V28_HIdx(outMap, "planid")
    oOff = V28_FirstNonZero(V28_HIdx(outMap, "officialplanname"), V28_HIdx(outMap, "planname"))
    oRK = V28_HIdx(outMap, "recordkeeperid")

    oClean = V28_HIdx(outMap, "fundnameclean")
    oDisp = V28_FirstNonZero(V28_HIdx(outMap, "fundnamedisplay"), V28_HIdx(outMap, "name"))
    oTicker = V28_HIdx(outMap, "ticker")
    oMV = V28_HIdx(outMap, "marketvalue")

    oPlanAssets = V28_HIdx(outMap, "planassets")
    oPctPlan = V28_FirstNonZero(V28_HIdx(outMap, "assetsinplan"), V28_HIdx(outMap, "pctassetsinplan"), V28_HIdx(outMap, "%assetsinplan"))
    oPctTotal = V28_FirstNonZero(V28_HIdx(outMap, "%oftotalassets"), V28_HIdx(outMap, "percentoftotalassets"), V28_HIdx(outMap, "pctoftotalassets"), V28_HIdx(outMap, "percentoftotal"))       ' "% OF TOTAL ASSETS" (normalized)

    oBC = V28_HIdx(outMap, "broadcategory")
    oBA = V28_HIdx(outMap, "broadassetclass")
    oCat = V28_HIdx(outMap, "category")
    oOrder = V28_HIdx(outMap, "order")

    oIdxBench = V28_HIdx(outMap, "indexbenchmark")
    oIdxSym = V28_HIdx(outMap, "indexsymbol")

    ' Metrics output
    oER = V28_HIdx(outMap, "expenseratio")
    oRet1 = V28_FirstNonZero(V28_HIdx(outMap, "return1yr"), V28_HIdx(outMap, "return1year"))
    oRet3 = V28_FirstNonZero(V28_HIdx(outMap, "return3yrs"), V28_HIdx(outMap, "return3years"))
    oRet5 = V28_FirstNonZero(V28_HIdx(outMap, "return5yrs"), V28_HIdx(outMap, "return5years"))
    oRet10 = V28_FirstNonZero(V28_HIdx(outMap, "return10yrs"), V28_HIdx(outMap, "return10years"))
    oStd5 = V28_FirstNonZero(V28_HIdx(outMap, "stddev5years"), V28_HIdx(outMap, "stddev5yr"), V28_HIdx(outMap, "stddev5yrs"))

    oR1 = V28_FirstNonZero(V28_HIdx(outMap, "rankincategory1yr"), V28_HIdx(outMap, "rankincategory1year"), V28_HIdx(outMap, "percentrankincategory1yr"), V28_HIdx(outMap, "rank1yr"), V28_HIdx(outMap, "rank1year"))
    oR3 = V28_FirstNonZero(V28_HIdx(outMap, "rankincategory3yrs"), V28_HIdx(outMap, "rankincategory3years"), V28_HIdx(outMap, "percentrankincategory3yrs"), V28_HIdx(outMap, "rank3yrs"), V28_HIdx(outMap, "rank3years"))
    oR5 = V28_FirstNonZero(V28_HIdx(outMap, "rankincategory5yrs"), V28_HIdx(outMap, "rankincategory5years"), V28_HIdx(outMap, "percentrankincategory5yrs"), V28_HIdx(outMap, "rank5yrs"), V28_HIdx(outMap, "rank5years"))
    oR10 = V28_FirstNonZero(V28_HIdx(outMap, "rankincategory10yrs"), V28_HIdx(outMap, "rankincategory10years"), V28_HIdx(outMap, "percentrankincategory10yrs"), V28_HIdx(outMap, "rank10yrs"), V28_HIdx(outMap, "rank10years"))

    oIR1 = V28_FirstNonZero(V28_HIdx(outMap, "index1yr"), V28_HIdx(outMap, "index1year"), V28_HIdx(outMap, "indexreturn1yr"), V28_HIdx(outMap, "indexreturn1year"))
    oIR3 = V28_FirstNonZero(V28_HIdx(outMap, "index3yrs"), V28_HIdx(outMap, "index3years"), V28_HIdx(outMap, "indexreturn3yrs"), V28_HIdx(outMap, "indexreturn3years"))
    oIR5 = V28_FirstNonZero(V28_HIdx(outMap, "index5yrs"), V28_HIdx(outMap, "index5years"), V28_HIdx(outMap, "indexreturn5yrs"), V28_HIdx(outMap, "indexreturn5years"))
    oIR10 = V28_FirstNonZero(V28_HIdx(outMap, "index10yrs"), V28_HIdx(outMap, "index10years"), V28_HIdx(outMap, "indexreturn10yrs"), V28_HIdx(outMap, "indexreturn10years"))
    oIStd = V28_FirstNonZero(V28_HIdx(outMap, "5yrstddev"), V28_HIdx(outMap, "5yearstddev"), V28_HIdx(outMap, "stddev5years"), V28_HIdx(outMap, "indexstddev5years"), V28_HIdx(outMap, "indexstddev5yr"))

    oCA1 = V28_FirstNonZero(V28_HIdx(outMap, "categoryaverage1yr"), V28_HIdx(outMap, "categoryaverage1year"), V28_HIdx(outMap, "categoryaveragereturn1yr"), V28_HIdx(outMap, "categoryaveragereturn1year"))
    oCA3 = V28_FirstNonZero(V28_HIdx(outMap, "categoryaverage3yrs"), V28_HIdx(outMap, "categoryaverage3years"), V28_HIdx(outMap, "categoryaveragereturn3yrs"), V28_HIdx(outMap, "categoryaveragereturn3years"))
    oCA5 = V28_FirstNonZero(V28_HIdx(outMap, "categoryaverage5yrs"), V28_HIdx(outMap, "categoryaverage5years"), V28_HIdx(outMap, "categoryaveragereturn5yrs"), V28_HIdx(outMap, "categoryaveragereturn5years"))
    oCA10 = V28_FirstNonZero(V28_HIdx(outMap, "categoryaverage10yrs"), V28_HIdx(outMap, "categoryaverage10years"), V28_HIdx(outMap, "categoryaveragereturn10yrs"), V28_HIdx(outMap, "categoryaveragereturn10years"))

    '========================
    ' YC_Perf columns (exact headers normalized)
    '========================
    yName = V28_HIdx(yMap, "name")
    yTicker = V28_HIdx(yMap, "ticker")
    yBC = V28_HIdx(yMap, "broadcategory")
    yBA = V28_HIdx(yMap, "broadassetclass")
    yCat = V28_HIdx(yMap, "category")
    yPlanAssets = V28_HIdx(yMap, "planassets")
    yPctPlan = V28_HIdx(yMap, "%assetsinplan")

    yER = V28_HIdx(yMap, "expenseratio")
    yRet1 = V28_HIdx(yMap, "return1yr")
    yRet3 = V28_HIdx(yMap, "return3yrs")
    yRet5 = V28_HIdx(yMap, "return5yrs")
    yRet10 = V28_HIdx(yMap, "return10yrs")
    yStd5 = V28_HIdx(yMap, "stddev5years")

    yR1 = V28_FirstNonZero(V28_HIdx(yMap, "rankincategory1yr"), V28_HIdx(yMap, "rankincategory1year"), V28_HIdx(yMap, "percentrankincategory1yr"))
    yR3 = V28_FirstNonZero(V28_HIdx(yMap, "rankincategory3yrs"), V28_HIdx(yMap, "rankincategory3years"), V28_HIdx(yMap, "percentrankincategory3yrs"))
    yR5 = V28_FirstNonZero(V28_HIdx(yMap, "rankincategory5yrs"), V28_HIdx(yMap, "rankincategory5years"), V28_HIdx(yMap, "percentrankincategory5yrs"))
    yR10 = V28_FirstNonZero(V28_HIdx(yMap, "rankincategory10yrs"), V28_HIdx(yMap, "rankincategory10years"), V28_HIdx(yMap, "percentrankincategory10yrs"))

    yIdxBench = V28_HIdx(yMap, "indexbenchmark")
    yIdxSym = V28_HIdx(yMap, "indexsymbol")

    yIR1 = V28_FirstNonZero(V28_HIdx(yMap, "index1yr"), V28_HIdx(yMap, "index1year"))
    yIR3 = V28_FirstNonZero(V28_HIdx(yMap, "index3yrs"), V28_HIdx(yMap, "index3years"))
    yIR5 = V28_FirstNonZero(V28_HIdx(yMap, "index5yrs"), V28_HIdx(yMap, "index5years"))
    yIR10 = V28_FirstNonZero(V28_HIdx(yMap, "index10yrs"), V28_HIdx(yMap, "index10years"))
    yIStd = V28_FirstNonZero(V28_HIdx(yMap, "5yrstddev"), V28_HIdx(yMap, "5yearstddev"), V28_HIdx(yMap, "stddev5years"))

    yCA1 = V28_FirstNonZero(V28_HIdx(yMap, "categoryaverage1yr"), V28_HIdx(yMap, "categoryaverage1year"))
    yCA3 = V28_FirstNonZero(V28_HIdx(yMap, "categoryaverage3yrs"), V28_HIdx(yMap, "categoryaverage3years"))
    yCA5 = V28_FirstNonZero(V28_HIdx(yMap, "categoryaverage5yrs"), V28_HIdx(yMap, "categoryaverage5years"))
    yCA10 = V28_FirstNonZero(V28_HIdx(yMap, "categoryaverage10yrs"), V28_HIdx(yMap, "categoryaverage10years"))

    If yTicker = 0 Or yName = 0 Then Err.Raise vbObjectError + 2, , "YC_Perf must include Name and Ticker."

    '========================
    ' PlanKey dict
    '========================
    Set dictPlan = CreateObject("Scripting.Dictionary")
    If Not loPK Is Nothing Then
        If Not loPK.DataBodyRange Is Nothing Then
            pkArr = loPK.DataBodyRange.Value2
            Set pkMap = V28_HeaderMap(loPK)
            pkPlan = V28_HIdx(pkMap, "planid")
            pkName = V28_HIdx(pkMap, "officialplanname")
            If pkPlan > 0 And pkName > 0 Then
                For r = 1 To UBound(pkArr, 1)
                    p = Trim$(CStr(pkArr(r, pkPlan)))
                    If Len(p) > 0 Then
                        If Not dictPlan.Exists(p) Then dictPlan.Add p, pkArr(r, pkName)
                    End If
                Next r
            End If
        End If
    End If

    ' AsOf fallback
    asOfFallback = vbNullString
    On Error Resume Next
    asOfFallback = wb.Names("cfgAsOfDate").RefersToRange.Value2
    On Error GoTo Fail

    '========================
    ' Plan totals
    '========================
    Set dictPlanTot = CreateObject("Scripting.Dictionary")
    grandTot = 0#
    For i = 1 To nHold
        pID = Trim$(CStr(hArr(i, hPlan)))
        If Len(pID) > 0 Then
            mv = V28_ToDouble(hArr(i, hMV))
            If dictPlanTot.Exists(pID) Then
                dictPlanTot(pID) = dictPlanTot(pID) + mv
            Else
                dictPlanTot.Add pID, mv
            End If
        End If
        grandTot = grandTot + V28_ToDouble(hArr(i, hMV))
    Next i

    '========================
    ' YC lookup by ticker
    '========================
    Set dictY = CreateObject("Scripting.Dictionary")
    For r = 1 To UBound(yArr, 1)
        tk = UCase$(Trim$(CStr(yArr(r, yTicker))))
        If Len(tk) > 0 Then
            If Not dictY.Exists(tk) Then dictY.Add tk, r
        End If
    Next r

    '========================
    ' Order map dict from tblYC_Order (broad|asset|category|)
    '========================
    Set dictOrd = CreateObject("Scripting.Dictionary")
    oBroad = V28_HIdx(oMap, "broadcategory")
    oAsset = V28_HIdx(oMap, "broadassetclass")
    oC = V28_HIdx(oMap, "category")
    oO = V28_HIdx(oMap, "order")

    For r = 1 To UBound(oArr, 1)
        bcS = V28_Key(CStr(oArr(r, oBroad)))
        baS = V28_Key(CStr(oArr(r, oAsset)))
        catS = V28_Key(V28_NoHyphenTD(CStr(oArr(r, oC))))
        ordN = CLng(V28_ToDouble(oArr(r, oO)))

        k0 = bcS & "|" & baS & "|" & catS & "|"
        If ordN > 0 Then
            If Not dictOrd.Exists(k0) Then
                dictOrd.Add k0, ordN
            ElseIf ordN < dictOrd(k0) Then
                dictOrd(k0) = ordN
            End If
        End If
    Next r

    '========================
    ' Output array
    '========================
    ReDim outArr(1 To nHold, 1 To outCols)

    For i = 1 To nHold

        planID = Trim$(CStr(hArr(i, hPlan)))
        mvHold = V28_ToDouble(hArr(i, hMV))
        tkHold = UCase$(Trim$(CStr(IIf(hTick > 0, hArr(i, hTick), ""))))
        cleanNm = Trim$(CStr(hArr(i, hClean)))
        dispNm = Trim$(CStr(IIf(hDisp > 0, hArr(i, hDisp), "")))
        rkVal = Trim$(CStr(IIf(hRK > 0, hArr(i, hRK), "")))

        If oPlan > 0 Then outArr(i, oPlan) = planID
        If oRK > 0 Then outArr(i, oRK) = rkVal
        If oClean > 0 Then outArr(i, oClean) = cleanNm
        If oTicker > 0 Then outArr(i, oTicker) = tkHold
        If oMV > 0 Then outArr(i, oMV) = mvHold

        If oAsOf > 0 Then
            If hAsOf > 0 Then
                outArr(i, oAsOf) = hArr(i, hAsOf)
            Else
                outArr(i, oAsOf) = asOfFallback
            End If
        End If

        If oOff > 0 Then
            If dictPlan.Exists(planID) Then outArr(i, oOff) = dictPlan(planID)
        End If

        planTot = 0#
        If dictPlanTot.Exists(planID) Then planTot = dictPlanTot(planID)

        If oPlanAssets > 0 Then outArr(i, oPlanAssets) = planTot
        If oPctPlan > 0 Then
            If planTot > 0 Then outArr(i, oPctPlan) = mvHold / planTot Else outArr(i, oPctPlan) = 0#
        End If
        If oPctTotal > 0 Then
            If grandTot > 0 Then outArr(i, oPctTotal) = mvHold / grandTot Else outArr(i, oPctTotal) = 0#
        End If

        yRow = 0
        If Len(tkHold) > 0 And dictY.Exists(tkHold) Then yRow = dictY(tkHold)

        bc = ""
        ba = ""
        cat = ""
        idxSym = ""

        If yRow > 0 Then

            If Len(dispNm) = 0 Then dispNm = Trim$(CStr(yArr(yRow, yName)))
            If oDisp > 0 Then outArr(i, oDisp) = dispNm

            If yBC > 0 Then bc = Trim$(CStr(V28_SanitizeYCValue(yArr(yRow, yBC))))
            If yBA > 0 Then ba = Trim$(CStr(V28_SanitizeYCValue(yArr(yRow, yBA))))
            If yCat > 0 Then cat = Trim$(CStr(V28_SanitizeYCValue(yArr(yRow, yCat))))
            cat = V28_CleanCategory(V28_NoHyphenTD(cat))

            If oBC > 0 Then outArr(i, oBC) = bc
            If oBA > 0 Then outArr(i, oBA) = ba
            If oCat > 0 Then outArr(i, oCat) = cat

            If oPlanAssets > 0 And yPlanAssets > 0 Then outArr(i, oPlanAssets) = V28_SanitizeYCValue(yArr(yRow, yPlanAssets))
            If oPctPlan > 0 And yPctPlan > 0 Then outArr(i, oPctPlan) = V28_SanitizeYCValue(yArr(yRow, yPctPlan))

            If oER > 0 And yER > 0 Then outArr(i, oER) = V28_SanitizeYCValue(yArr(yRow, yER))
            If oRet1 > 0 And yRet1 > 0 Then outArr(i, oRet1) = V28_SanitizeYCValue(yArr(yRow, yRet1))
            If oRet3 > 0 And yRet3 > 0 Then outArr(i, oRet3) = V28_SanitizeYCValue(yArr(yRow, yRet3))
            If oRet5 > 0 And yRet5 > 0 Then outArr(i, oRet5) = V28_SanitizeYCValue(yArr(yRow, yRet5))
            If oRet10 > 0 And yRet10 > 0 Then outArr(i, oRet10) = V28_SanitizeYCValue(yArr(yRow, yRet10))
            If oStd5 > 0 And yStd5 > 0 Then outArr(i, oStd5) = V28_SanitizeYCValue(yArr(yRow, yStd5))

            If oR1 > 0 And yR1 > 0 Then outArr(i, oR1) = V28_SanitizeYCValue(yArr(yRow, yR1))
            If oR3 > 0 And yR3 > 0 Then outArr(i, oR3) = V28_SanitizeYCValue(yArr(yRow, yR3))
            If oR5 > 0 And yR5 > 0 Then outArr(i, oR5) = V28_SanitizeYCValue(yArr(yRow, yR5))
            If oR10 > 0 And yR10 > 0 Then outArr(i, oR10) = V28_SanitizeYCValue(yArr(yRow, yR10))

            If oIdxBench > 0 And yIdxBench > 0 Then outArr(i, oIdxBench) = V28_SanitizeYCValue(yArr(yRow, yIdxBench))
            If oIdxSym > 0 And yIdxSym > 0 Then
                idxSym = Trim$(CStr(V28_SanitizeYCValue(yArr(yRow, yIdxSym))))
                outArr(i, oIdxSym) = idxSym
            End If

            If oIR1 > 0 And yIR1 > 0 Then outArr(i, oIR1) = V28_SanitizeYCValue(yArr(yRow, yIR1))
            If oIR3 > 0 And yIR3 > 0 Then outArr(i, oIR3) = V28_SanitizeYCValue(yArr(yRow, yIR3))
            If oIR5 > 0 And yIR5 > 0 Then outArr(i, oIR5) = V28_SanitizeYCValue(yArr(yRow, yIR5))
            If oIR10 > 0 And yIR10 > 0 Then outArr(i, oIR10) = V28_SanitizeYCValue(yArr(yRow, yIR10))
            If oIStd > 0 And yIStd > 0 Then outArr(i, oIStd) = V28_SanitizeYCValue(yArr(yRow, yIStd))

            If oCA1 > 0 And yCA1 > 0 Then outArr(i, oCA1) = V28_SanitizeYCValue(yArr(yRow, yCA1))
            If oCA3 > 0 And yCA3 > 0 Then outArr(i, oCA3) = V28_SanitizeYCValue(yArr(yRow, yCA3))
            If oCA5 > 0 And yCA5 > 0 Then outArr(i, oCA5) = V28_SanitizeYCValue(yArr(yRow, yCA5))
            If oCA10 > 0 And yCA10 > 0 Then outArr(i, oCA10) = V28_SanitizeYCValue(yArr(yRow, yCA10))
        Else
            If oDisp > 0 Then outArr(i, oDisp) = IIf(Len(dispNm) > 0, dispNm, cleanNm)
        End If

        ' Target Date override (year extracted from dispName first)
        tdCat = ""
        tdOrd = 0
        V28_TargetDate dispNm, cleanNm, tdCat, tdOrd
        If tdOrd > 0 Then
            bc = "Allocation": ba = "Allocation": cat = tdCat
            If oBC > 0 Then outArr(i, oBC) = bc
            If oBA > 0 Then outArr(i, oBA) = ba
            If oCat > 0 Then outArr(i, oCat) = cat
        Else
            svBroad = "": svAsset = "": svCat = "": svOrd = 0
            If V28_StableValueCategory(dispNm, cleanNm, svBroad, svAsset, svCat, svOrd) Then
                bc = svBroad: ba = svAsset: cat = svCat
                If oBC > 0 Then outArr(i, oBC) = bc
                If oBA > 0 Then outArr(i, oBA) = ba
                If oCat > 0 Then outArr(i, oCat) = cat
            End If
        End If

        ' Final Order
        ordFinal = 0
        If tdOrd > 0 Then
            ordFinal = tdOrd
        ElseIf svOrd > 0 Then
            ordFinal = svOrd
        Else
            k0 = V28_Key(bc) & "|" & V28_Key(ba) & "|" & V28_Key(cat) & "|"
            If dictOrd.Exists(k0) Then ordFinal = dictOrd(k0)
        End If
        If oOrder > 0 Then outArr(i, oOrder) = ordFinal

    Next i

    V28_ClearFilters loOut
    ResizeTable loOut, nHold
    loOut.DataBodyRange.Value2 = outArr

    If oPctPlan > 0 Then loOut.ListColumns(oPctPlan).DataBodyRange.NumberFormat = "0.00%"
    If oPctTotal > 0 Then loOut.ListColumns(oPctTotal).DataBodyRange.NumberFormat = "0.00%"

ExitHere:
    Application.Calculation = priorCalc
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

Fail:
    MsgBox "Build_02_Plans_V28 FAILED: " & Err.Description, vbCritical
    Resume ExitHere

End Sub

Private Sub V28_TargetDate(ByVal dispName As String, ByVal cleanName As String, ByRef outCategory As String, ByRef outOrder As Long)

    Dim s As String
    Dim yr As Long
    Dim y As Long

    outCategory = vbNullString
    outOrder = 0

    s = LCase$(dispName & " " & cleanName)

    If InStr(1, s, "target", vbTextCompare) = 0 Or InStr(1, s, "date", vbTextCompare) = 0 Then Exit Sub
    If InStr(1, s, "retirement income", vbTextCompare) > 0 Then outCategory = "Target Date Retirement": outOrder = 1: Exit Sub

    yr = 0
    For y = 2000 To 2075
        If InStr(1, s, CStr(y), vbTextCompare) > 0 Then yr = y: Exit For
    Next y

    If yr = 0 Then outCategory = "Target Date Retirement": outOrder = 1: Exit Sub
    If yr <= 2010 Then outCategory = "Target Date 2000-2010": outOrder = 2: Exit Sub
    If yr = 2015 Then outCategory = "Target Date 2015": outOrder = 3: Exit Sub
    If yr = 2020 Then outCategory = "Target Date 2020": outOrder = 4: Exit Sub
    If yr = 2025 Then outCategory = "Target Date 2025": outOrder = 5: Exit Sub
    If yr = 2030 Then outCategory = "Target Date 2030": outOrder = 6: Exit Sub
    If yr = 2035 Then outCategory = "Target Date 2035": outOrder = 7: Exit Sub
    If yr = 2040 Then outCategory = "Target Date 2040": outOrder = 8: Exit Sub
    If yr = 2045 Then outCategory = "Target Date 2045": outOrder = 9: Exit Sub
    If yr = 2050 Then outCategory = "Target Date 2050": outOrder = 10: Exit Sub
    If yr = 2055 Then outCategory = "Target Date 2055": outOrder = 11: Exit Sub
    If yr = 2060 Then outCategory = "Target Date 2060": outOrder = 12: Exit Sub

    If yr >= 2065 Then
        outCategory = "Target Date 2065+"
        outOrder = 13
        If yr >= 2070 Or InStr(1, s, "2070", vbTextCompare) > 0 Then outOrder = 14
    End If

End Sub

Private Function V28_FindTable(ByVal wb As Workbook, ParamArray names() As Variant) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim n As Variant
    Dim nameKey As String

    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            For Each n In names
                nameKey = LCase$(Trim$(CStr(n)))
                If LCase$(lo.Name) = nameKey Then
                    Set V28_FindTable = lo
                    Exit Function
                End If
            Next n
        Next lo
    Next ws
End Function

Private Function V28_StableValueCategory(ByVal dispName As String, ByVal cleanName As String, ByRef outBroad As String, ByRef outAsset As String, ByRef outCategory As String, ByRef outOrder As Long) As Boolean
    Dim s As String
    s = LCase$(dispName & " " & cleanName)

    outBroad = vbNullString
    outAsset = vbNullString
    outCategory = vbNullString
    outOrder = 0

    If InStr(1, s, "stable value", vbTextCompare) > 0 Then
        outBroad = "Fixed Income"
        outAsset = "Stable"
        outCategory = "Stable"
        outOrder = 53
        V28_StableValueCategory = True
        Exit Function
    End If

    If InStr(1, s, "guaranteed interest", vbTextCompare) > 0 Then
        outBroad = "Fixed Income"
        outAsset = "Stable"
        outCategory = "Stable"
        outOrder = 53
        V28_StableValueCategory = True
        Exit Function
    End If

    If InStr(1, s, "guaranteed income", vbTextCompare) > 0 Then
        outBroad = "Fixed Income"
        outAsset = "Stable"
        outCategory = "Stable"
        outOrder = 53
        V28_StableValueCategory = True
    End If
End Function

Private Function V28_SanitizeYCValue(ByVal v As Variant) As Variant
    Dim s As String

    If IsError(v) Then
        V28_SanitizeYCValue = vbNullString
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        V28_SanitizeYCValue = v
        Exit Function
    End If

    If InStr(1, s, "ERR:", vbTextCompare) > 0 Then
        V28_SanitizeYCValue = vbNullString
        Exit Function
    End If

    If InStr(1, s, "NOT AUTH", vbTextCompare) > 0 Then
        V28_SanitizeYCValue = vbNullString
        Exit Function
    End If

    If LCase$(s) = "n/a" Or LCase$(s) = "na" Then
        V28_SanitizeYCValue = vbNullString
        Exit Function
    End If

    V28_SanitizeYCValue = v
End Function

Private Function V28_HeaderMap(ByVal lo As ListObject) As Object
    Dim d As Object
    Dim j As Long

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For j = 1 To lo.ListColumns.Count
        d(V28_NormHeader(lo.ListColumns(j).Name)) = j
    Next j
    Set V28_HeaderMap = d
End Function

Private Function V28_HIdx(ByVal d As Object, ByVal nameKey As String) As Long
    nameKey = V28_NormHeader(nameKey)
    If d.Exists(nameKey) Then V28_HIdx = CLng(d(nameKey)) Else V28_HIdx = 0
End Function

Private Function V28_FirstNonZero(ParamArray vals() As Variant) As Long
    Dim i As Long
    For i = LBound(vals) To UBound(vals)
        If CLng(vals(i)) > 0 Then V28_FirstNonZero = CLng(vals(i)): Exit Function
    Next i
    V28_FirstNonZero = 0
End Function

Private Function V28_NormHeader(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(s))
    t = Replace(t, " ", "")
    t = Replace(t, "_", "")
    t = Replace(t, "-", "")
    t = Replace(t, "%", "")
    t = Replace(t, ".", "")
    V28_NormHeader = t
End Function

Private Function V28_Key(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(s))
    t = Replace(t, "target-date", "target date")
    t = Replace(t, ".", "")
    t = Replace(t, ChrW(160), " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    V28_Key = t
End Function

Private Function V28_NoHyphenTD(ByVal s As String) As String
    V28_NoHyphenTD = Replace(s, "Target-Date", "Target Date", , , vbTextCompare)
End Function

Private Function V28_CleanCategory(ByVal s As String) As String
    s = Trim$(s)
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    s = V28_NoHyphenTD(s)
    V28_CleanCategory = s
End Function

Private Sub V28_ClearFilters(ByVal lo As ListObject)
    On Error Resume Next
    If Not lo.AutoFilter Is Nothing Then
        If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
    End If
    On Error GoTo 0
End Sub

Private Sub ResizeTable(ByVal lo As ListObject, ByVal dataRows As Long)
    Dim ws As Worksheet
    Dim topLeft As Range
    Dim totalCols As Long
    Dim newRange As Range

    Set ws = lo.Parent
    Set topLeft = lo.Range.Cells(1, 1)
    totalCols = lo.ListColumns.Count
    Set newRange = ws.Range(topLeft, topLeft.Offset(dataRows, totalCols - 1))
    lo.Resize newRange
End Sub

Private Function V28_ToDouble(ByVal v As Variant) As Double
    Dim s As String
    On Error GoTo Fail
    If IsNumeric(v) Then V28_ToDouble = CDbl(v): Exit Function
    s = Trim$(CStr(v))
    s = Replace(s, "$", "")
    s = Replace(s, ",", "")
    s = Replace(s, "(", "-")
    s = Replace(s, ")", "")
    If IsNumeric(s) Then V28_ToDouble = CDbl(s) Else V28_ToDouble = 0#
    Exit Function
Fail:
    V28_ToDouble = 0#
End Function
