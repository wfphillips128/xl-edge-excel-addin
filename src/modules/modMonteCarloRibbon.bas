Attribute VB_Name = "modMonteCarloRibbon"
' =============================================================================
' modMonteCarloRibbon - the Monte Carlo and statistics buttons on the Stat Tools menu.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' UI ONLY. Every MsgBox and InputBox in this feature is here; every decision it
' makes is in modMonteCarlo, which can be exercised without a dialog appearing.
'
' Ribbon callbacks must be PUBLIC. A private one fails at load with "callback
' not found" and Excel does not say which one it could not find.
'
' Callback names must also be UNIQUE across the whole VBA project. The ribbon
' finds them by bare name, so a Public procedure of the same name in any other
' module makes it fail with "Cannot run the macro" - which is exactly what
' happened when modMonteCarlo also had a McInstallLibrary.
'
' Control ids in ribbon - Monte Carlo menu items.xml:
'   McGalCont   -> McPickDistribution   (Continuous gallery)
'   McGalDisc   -> McPickDistribution   (Discrete gallery)
'   McC_*       -> McPickCopula         (Insert Monte Carlo Copula menu, including
'                                        McC_ClaytonNeg and McC_FrankNeg)
'   McT_*       -> McPickTimeSeries     (Insert Time Series menu:
'                                        simulators and Fit functions)
'   McX_*       -> McPickDiagnostic     (Insert Statistical Diagnostics menu, and the
'                                        Test a series section of Insert Time Series)
'   McB_*       -> McPickBootstrap      (Insert Bootstrap menu)
'   McP_*       -> McPickPortfolio      (Insert Portfolio menu)
'   McStatsBtn          -> McInsertStats                (Insert Monte Carlo Statistics menu)
'   McStatsDetailBtn    -> McInsertStatsDetail
'   McVarTableBtn       -> McInsertVariablesTable
'   McVarTableDetailBtn -> McInsertVariablesTableDetail
'   McHistBtn           -> McInsertHistogram
'   McRiskBtn           -> McInsertRiskMeasures
'   McChartSCurveBtn  -> McChartSCurve      (Insert Monte Carlo Chart menu)
'   McChartHistBtn    -> McChartHistogram
'   McChartTornadoBtn -> McChartTornado
'   McChartFanBtn     -> McChartFan
'   McLibBtn    -> McInstallLibrary
' =============================================================================
Option Explicit

Private Const DIALOG_TITLE As String = "Monte Carlo"


' --- ribbon callbacks --------------------------------------------------------

' Both galleries share this callback. A gallery's onAction takes the clicked
' item's id and position, not just the control, so the signature differs from
' a button's - get it wrong and the ribbon reports it cannot run the macro.
Public Sub McPickDistribution(control As IRibbonControl, id As String, index As Integer)
    Dim idx As Long
    idx = modMonteCarlo.McFindByItemId(id)
    If idx = 0 Then
        Warn "The ribbon item " & id & " is not in the distribution catalog." & vbCrLf & vbCrLf & _
             "The item ids in the ribbon XML and in modMonteCarlo.McCatalog have drifted apart."
        Exit Sub
    End If
    InsertDistribution modMonteCarlo.McCatalogItem(idx), False
End Sub

' Every copula button shares this callback and is told apart by its id.
Public Sub McPickCopula(control As IRibbonControl)
    Dim entry As Variant
    entry = modMonteCarlo.McCopulaByItemId(control.id)
    If IsEmpty(entry) Then
        Warn "The ribbon item " & control.id & " is not in the copula catalog." & vbCrLf & vbCrLf & _
             "The button ids in the ribbon XML and in modMonteCarlo.McCopulaCatalog have drifted apart."
        Exit Sub
    End If
    InsertDistribution entry, True
End Sub

' Every time-series button shares this callback. Simulators go through the
' distribution worker (they take the same Trials / VarID tail); Fit functions
' write a labeled block of estimates from a history the user selects.
Public Sub McPickTimeSeries(control As IRibbonControl)
    Dim entry As Variant
    entry = modMonteCarlo.McTSByItemId(control.id)
    If IsEmpty(entry) Then
        Warn "The ribbon item " & control.id & " is not in the time-series catalog." & vbCrLf & vbCrLf & _
             "The button ids in the ribbon XML and in modMonteCarlo.McTSCatalog have drifted apart."
        Exit Sub
    End If
    If CStr(entry(4)) = "sim" Then
        InsertDistribution entry, False, True
    Else
        InsertTSFit entry
    End If
End Sub

' The Diagnostics buttons, and the series tests on the Time Series menu. Data is
' either one table of history (one variable per column; names from the row above)
' or the spilled results of several variables, Ctrl-clicked - the same choice the
' Variables Table offers. Regression items ask for Y and X separately instead.
Public Sub McPickDiagnostic(control As IRibbonControl)
    Dim wb As Workbook
    Dim picked As Range, area As Range, anchor As Range, target As Range, xr As Range, yr As Range
    Dim refs As New Collection, labels As New Collection, seen As New Collection, anchors As New Collection
    Dim dataRef As String, namesRef As String, formulaText As String, key As String, startAt As String
    Dim opt1 As String, opt2 As String, opt3 As String, answer As String, title As String, sizeArg As String
    Dim promptText As String
    Dim n As Long, k As Long, added As Long
    Dim plain As Boolean, oneCol As Boolean
    Dim size As Variant

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    title = Mid$(control.id, 5)
    If modMonteCarlo.McDiagIsRegression(control.id) Then
        PickRegression control.id
        Exit Sub
    End If
    oneCol = modMonteCarlo.McDiagIsOneColumn(control.id)

    Select Case True
        Case oneCol
            promptText = "Select the SERIES - one column, oldest first (a header above it names it)," & vbCrLf & _
                         "or any cell of a spilled result."
        Case control.id = "McX_Benford"
            promptText = "Select the AMOUNTS to test - any shape; blanks, text and zeros are left out." & vbCrLf & _
                         "Benford's law needs several hundred amounts spanning a few orders of magnitude."
        Case control.id = "McX_Ellipse"
            promptText = "Select the TWO variables - X then Y:" & vbCrLf & vbCrLf & _
                         "  - a two-column table (its header row names them), or" & vbCrLf & _
                         "  - any cell of each one's spilled trials; hold Ctrl to pick the second."
        Case Else
            promptText = "Select the DATA - one variable per column:" & vbCrLf & vbCrLf & _
                         "  - a table of history (its header row, if any, names the variables), or" & vbCrLf & _
                         "  - any cell of each variable's spilled trials; hold Ctrl to pick several."
    End Select
    If TypeName(Selection) = "Range" Then startAt = Selection.Address(External:=False)
    On Error Resume Next
    Set picked = Application.InputBox(prompt:=promptText, title:=DIALOG_TITLE, Default:=startAt, Type:=8)
    On Error GoTo Oops
    If picked Is Nothing Then Exit Sub

    ' One plain block (not part of a spilled result) is a table of history.
    Set anchor = modMonteCarlo.McSpillAnchor(picked.Areas(1))
    plain = (picked.Areas.count = 1 And picked.Cells.count > 1 And Not anchor.HasSpill)
    If plain Then
        n = picked.rows.count
        k = picked.Columns.count
    Else
        For Each area In picked.Areas
            Set anchor = modMonteCarlo.McSpillAnchor(area)
            key = anchor.Worksheet.name & "!" & anchor.Address
            If Not InCollection(seen, key) Then
                seen.Add key, key
                anchors.Add anchor
                If anchor.HasSpill Then
                    k = k + anchor.SpillingToRange.Columns.count
                    If n = 0 Then n = anchor.SpillingToRange.rows.count
                Else
                    k = k + 1
                End If
            End If
        Next area
    End If
    If n < 3 Then
        Warn "Select at least three rows of data."
        Exit Sub
    End If
    If oneCol And k <> 1 Then
        Warn "This test works on one series: select a single column."
        Exit Sub
    ElseIf control.id = "McX_Ellipse" And k <> 2 Then
        Warn "A confidence ellipse needs exactly two variables: X and Y."
        Exit Sub
    ElseIf k < 2 And Not oneCol And control.id <> "McX_Normal" And control.id <> "McX_Benford" Then
        Warn "This diagnostic compares variables: select at least two columns."
        Exit Sub
    End If

    Select Case control.id
        Case "McX_Correl"
            answer = AskText("Pearson or Spearman (rank) correlation?", "Pearson")
            If Len(answer) = 0 Then Exit Sub
            If UCase$(answer) = "SPEARMAN" Then opt2 = """Spearman"""
            answer = AskText("What should the LOWER triangle show? (the upper always shows R)" & vbCrLf & vbCrLf & _
                             "none = R again (a symmetric matrix)" & vbCrLf & _
                             "0 = only the strong pairs, |R| > 0.90" & vbCrLf & _
                             "1 = R squared" & vbCrLf & _
                             "2 = p-value (is the correlation real?)" & vbCrLf & _
                             "3 = Yes / No - significant at alpha?", "none")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "none" Then
                If Not (answer = "0" Or answer = "1" Or answer = "2" Or answer = "3") Then
                    Warn "Type none, 0, 1, 2 or 3."
                    Exit Sub
                End If
                opt1 = answer
                If answer = "3" Then
                    answer = AskText("Significance level alpha?", "0.05")
                    If Len(answer) = 0 Then Exit Sub
                    If answer <> "0.05" Then opt3 = answer
                End If
            End If
        Case "McX_Cov"
            Select Case MsgBox("Sample covariance (divides by n - 1)?" & vbCrLf & vbCrLf & _
                               "Yes: sample (the usual choice).   No: population (divides by n).", _
                               vbYesNoCancel + vbQuestion, DIALOG_TITLE)
                Case vbCancel: Exit Sub
                Case vbNo: opt1 = "FALSE"
            End Select
        Case "McX_Normal"
            answer = AskText("Which tests? SW = Shapiro-Wilk, AD = Anderson-Darling, JB = Jarque-Bera.", "SW,AD,JB")
            If Len(answer) = 0 Then Exit Sub
            If UCase$(Replace(answer, " ", "")) <> "SW,AD,JB" Then opt1 = """" & answer & """"
            If InStr(1, answer, "AD", vbTextCompare) > 0 Then
                answer = AskText("Anderson-Darling variant?" & vbCrLf & vbCrLf & _
                                 "Normal = mean and sd estimated (usual)" & vbCrLf & _
                                 "Unmodified = the same test, reporting the plain A2" & vbCrLf & _
                                 "LogNormal = test the logarithms (positive, right-skewed data)" & vbCrLf & _
                                 "Generic = the data are already standardized (e.g. residuals)", "Normal")
                If Len(answer) = 0 Then Exit Sub
                If UCase$(answer) <> "NORMAL" Then opt2 = """" & answer & """"
            End If
            answer = AskText("Significance level alpha?", "0.05")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.05" Then opt3 = answer
        Case "McX_Collin"
            answer = AskText("Which measure? VIF, Tolerance (1 / VIF), R2, or All three.", "VIF")
            If Len(answer) = 0 Then Exit Sub
            If UCase$(answer) <> "VIF" Then opt1 = """" & answer & """"
        Case "McX_Outliers"
            If n > 5000 Then
                If MsgBox("That is " & Format$(n, "#,##0") & " rows - the result has one row per observation. " & _
                          "Continue?", vbOKCancel + vbQuestion, DIALOG_TITLE) = vbCancel Then Exit Sub
            End If
        Case "McX_BoxCox"
            answer = AskText("Confidence level of the interval for lambda, as alpha (0.05 = 95%)?", "0.05")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.05" Then opt1 = answer
        Case "McX_Benford"
            answer = AskText("Which test?" & vbCrLf & vbCrLf & _
                             "1 = first digit (9 rows)" & vbCrLf & _
                             "2 = first two digits, 10-99 (90 rows) - the sharpest, e.g. for amounts just under a limit" & vbCrLf & _
                             "L2 = last two digits, 00-99 (100 rows) - rounded or invented amounts", "1")
            If Len(answer) = 0 Then Exit Sub
            Select Case UCase$(answer)
                Case "1"
                Case "2": opt1 = "2"
                Case "L2": opt1 = """L2"""
                Case Else
                    Warn "Type 1, 2 or L2."
                    Exit Sub
            End Select
            answer = AskText("Smallest amount to test? (Nigrini's convention is 10.)", "10")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "10" Then opt2 = answer
        Case "McX_Ellipse"
            answer = AskText("Which ellipse?" & vbCrLf & vbCrLf & _
                             "Prediction = where a NEW observation falls (the usual choice)" & vbCrLf & _
                             "Mean = where the true mean lies (shrinks as n grows)" & vbCrLf & _
                             "Normal = the bivariate normal contour, estimates taken as exact", "Prediction")
            If Len(answer) = 0 Then Exit Sub
            If UCase$(answer) <> "PREDICTION" Then opt2 = """" & answer & """"
            answer = AskText("Probability it should hold (0.95 = 95%)?", "0.95")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.95" Then opt1 = answer
        Case "McX_ACF", "McX_AutoCov"
            answer = AskText("Highest lag? (auto = MIN(10 LOG10(n), n - 1) = " & _
                             Application.WorksheetFunction.Min(Int(10 * Log(n) / Log(10#)), n - 1) & " here)", "auto")
            If Len(answer) = 0 Then Exit Sub
            If LCase$(answer) <> "auto" Then opt1 = answer
            If control.id = "McX_ACF" Then
                answer = AskText("Significance level alpha for the bands and the Ljung-Box test?", "0.05")
                If Len(answer) = 0 Then Exit Sub
                If answer <> "0.05" Then opt2 = answer
                answer = AskText("Testing the residuals of a fitted ARMA(p, q)? Type p + q so Ljung-Box " & _
                                 "uses the right degrees of freedom; otherwise 0.", "0")
                If Len(answer) = 0 Then Exit Sub
                If answer <> "0" Then opt3 = answer
            Else
                Select Case MsgBox("Divide by n - 1 (the sample variance at lag 0)?" & vbCrLf & vbCrLf & _
                                   "Yes: n - 1.   No: n (the usual time-series convention).", _
                                   vbYesNoCancel + vbQuestion, DIALOG_TITLE)
                    Case vbCancel: Exit Sub
                    Case vbNo: opt2 = """n"""
                End Select
            End If
        Case "McX_ARCH"
            answer = AskText("Highest lag order to test?", "5")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "5" Then opt1 = answer
            answer = AskText("Significance level alpha?", "0.05")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.05" Then opt2 = answer
        Case "McX_UnitRoot"
            Select Case MsgBox("Does the series trend?" & vbCrLf & vbCrLf & _
                               "Yes: test around a trend (constant and trend).   No: around a level (constant).", _
                               vbYesNoCancel + vbQuestion, DIALOG_TITLE)
                Case vbCancel: Exit Sub
                Case vbYes: opt1 = """ct"""
            End Select
            answer = AskText("Lags for the Augmented Dickey-Fuller test? (auto = chosen by AIC)", "auto")
            If Len(answer) = 0 Then Exit Sub
            If LCase$(answer) <> "auto" Then opt2 = answer
            answer = AskText("Significance level alpha?", "0.05")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.05" Then opt3 = answer
    End Select

    sizeArg = Replace(opt1, """", "")
    If control.id = "McX_Ellipse" Then sizeArg = opt3
    size = modMonteCarlo.McDiagSize(control.id, n, k, sizeArg)
    Set target = AskTarget("Where should the " & LCase$(title) & " block go?" & vbCrLf & vbCrLf & _
                           BlockSize(CLng(size(0)), CLng(size(1))) & _
                           IIf(control.id = "McX_Ellipse", " The chart is placed to the right.", ""))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, CLng(size(0)), CLng(size(1))) Then Exit Sub

    ' References are built only now: whether they need a sheet name depends on the target.
    If plain Then
        dataRef = picked.Address(External:=(picked.Worksheet.name <> target.Worksheet.name))
        If picked.Row > 1 Then
            If Application.WorksheetFunction.CountA(picked.rows(1).offset(-1, 0)) = k Then
                namesRef = picked.rows(1).offset(-1, 0).Address(External:=(picked.Worksheet.name <> target.Worksheet.name))
            End If
        End If
        If control.id = "McX_Ellipse" Then
            dataRef = "CHOOSECOLS(" & dataRef & ", 1), CHOOSECOLS(" & dataRef & ", 2)"
            Set xr = picked.Columns(1)
            Set yr = picked.Columns(2)
        End If
    Else
        For Each anchor In anchors
            refs.Add modMonteCarlo.McSpillReference(anchor, target)
            labels.Add modMonteCarlo.McLabelFragment(anchor, target)
        Next anchor
        If refs.count = 1 Then
            dataRef = refs(1)
            If oneCol Or control.id = "McX_Benford" Then namesRef = labels(1)
        Else
            dataRef = "HSTACK(" & JoinRefs(refs) & ")"
            If refs.count = k Then namesRef = "HSTACK(" & JoinRefs(labels) & ")"
        End If
        If control.id = "McX_Ellipse" Then
            If refs.count = 2 Then
                dataRef = JoinRefs(refs)
                Set xr = SpilledOrSelf(anchors(1))
                Set yr = SpilledOrSelf(anchors(2))
            Else
                dataRef = "CHOOSECOLS(" & refs(1) & ", 1), CHOOSECOLS(" & refs(1) & ", 2)"
                Set xr = SpilledOrSelf(anchors(1)).Columns(1)
                Set yr = SpilledOrSelf(anchors(1)).Columns(2)
            End If
        End If
    End If

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array(modMonteCarlo.McDiagFunction(control.id)), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildDiag(control.id, dataRef, namesRef, opt1, opt2, opt3)
    modMonteCarlo.McWriteFormula target, formulaText
    target.Worksheet.Calculate

    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The result came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Usual causes: text or blanks in the data, columns of different lengths, a column " & _
             "that never changes, too few values for the lags asked for, or (for multicollinearity) " & _
             "a variable that is an exact mix of the others. The formula has been left in " & _
             target.Address(False, False) & "."
        Exit Sub
    End If
    If control.id = "McX_Ellipse" Then
        modMonteCarloCharts.McDrawEllipse target.Worksheet, target, xr, yr, _
                                          target.offset(0, modMonteCarlo.MC_ELL_COLS + 1).Left, target.top
    End If
    AppStateManager.FastModeOff
    MsgBox title & " written to " & target.Address(False, False) & "." & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' A spilled result's whole range, or the cell itself when it does not spill.
Private Function SpilledOrSelf(ByVal anchor As Range) As Range
    If anchor.HasSpill Then
        Set SpilledOrSelf = anchor.SpillingToRange
    Else
        Set SpilledOrSelf = anchor
    End If
End Function

' Y and X for a regression: two selections with the same number of rows. Plain
' ranges or spilled results; returns False on Cancel or a mismatch (already said).
Private Function PickYX(ByRef yRange As Range, ByRef xRange As Range) As Boolean
    Dim yPick As Range, xPick As Range
    On Error Resume Next
    Set yPick = Application.InputBox(prompt:="Select Y - the variable to explain, one column " & _
                                     "(a header above it names it), or any cell of a spilled result.", _
                                     title:=DIALOG_TITLE, Type:=8)
    On Error GoTo 0
    If yPick Is Nothing Then Exit Function
    On Error Resume Next
    Set xPick = Application.InputBox(prompt:="Select X - the explanatory variables, one or more columns " & _
                                     "with the same rows as Y (headers above them name them).", _
                                     title:=DIALOG_TITLE, Type:=8)
    On Error GoTo 0
    If xPick Is Nothing Then Exit Function
    Set yRange = SpilledOrSelf(modMonteCarlo.McSpillAnchor(yPick))
    If Not modMonteCarlo.McSpillAnchor(yPick).HasSpill Then Set yRange = yPick
    Set xRange = SpilledOrSelf(modMonteCarlo.McSpillAnchor(xPick))
    If Not modMonteCarlo.McSpillAnchor(xPick).HasSpill Then Set xRange = xPick
    If yRange.Columns.count <> 1 Then
        Warn "Y must be a single column."
        Exit Function
    End If
    If yRange.rows.count <> xRange.rows.count Then
        Warn "Y has " & yRange.rows.count & " rows and X has " & xRange.rows.count & ". They must match, row for row."
        Exit Function
    End If
    If yRange.rows.count < xRange.Columns.count + 3 Then
        Warn "Too few rows: a regression needs more observations than coefficients."
        Exit Function
    End If
    PickYX = True
End Function

' A formula reference to a range: the spill reference ("A2#") when it is a whole
' spilled result, else its address - sheet-qualified when target is elsewhere.
Private Function RangeRef(ByVal rg As Range, ByVal target As Range) As String
    Dim anchor As Range
    Set anchor = modMonteCarlo.McSpillAnchor(rg)
    If anchor.HasSpill Then
        If anchor.SpillingToRange.Address = rg.Address Then
            RangeRef = modMonteCarlo.McSpillReference(anchor, target)
            Exit Function
        End If
    End If
    RangeRef = rg.Address(External:=(rg.Worksheet.name <> target.Worksheet.name))
End Function

' "HSTACK(Y header, X headers)" when every column has a header above it, else "".
Private Function YXNamesRef(ByVal yRange As Range, ByVal xRange As Range, ByVal target As Range) As String
    If yRange.Row = 1 Or xRange.Row = 1 Then Exit Function
    If Application.WorksheetFunction.CountA(yRange.rows(1).offset(-1, 0)) <> 1 Then Exit Function
    If Application.WorksheetFunction.CountA(xRange.rows(1).offset(-1, 0)) <> xRange.Columns.count Then Exit Function
    YXNamesRef = "HSTACK(" & RangeRef(yRange.rows(1).offset(-1, 0), target) & ", " & _
                 RangeRef(xRange.rows(1).offset(-1, 0), target) & ")"
End Function

' The five regression items: Y, X, intercept, then each one's own options.
Private Sub PickRegression(ByVal itemId As String)
    Dim wb As Workbook
    Dim yRange As Range, xRange As Range, target As Range
    Dim opt1 As String, opt2 As String, opt3 As String, answer As String, sizeArg As String
    Dim formulaText As String, title As String
    Dim n As Long, k As Long, added As Long
    Dim size As Variant
    Dim fromVer As String, why As String

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    title = Mid$(itemId, 5)
    If Not PickYX(yRange, xRange) Then Exit Sub
    n = yRange.rows.count
    k = xRange.Columns.count

    Select Case MsgBox("Include an intercept (constant) in the regression?" & vbCrLf & vbCrLf & _
                       "Yes: the usual choice.   No: fit through the origin.", vbYesNoCancel + vbQuestion, DIALOG_TITLE)
        Case vbCancel: Exit Sub
        Case vbNo: opt1 = "FALSE": sizeArg = "NOINT"
    End Select
    Select Case itemId
        Case "McX_Regress"
            answer = AskText("Confidence level of the coefficient intervals, as alpha (0.05 = 95%)?", "0.05")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "0.05" Then opt2 = answer
        Case "McX_Hetero"
            Select Case MsgBox("Robust Breusch-Pagan (Koenker)?" & vbCrLf & vbCrLf & _
                               "Yes: valid when the residuals are not normal (the usual choice).   " & _
                               "No: the original version.", vbYesNoCancel + vbQuestion, DIALOG_TITLE)
                Case vbCancel: Exit Sub
                Case vbNo: opt2 = "FALSE"
            End Select
        Case "McX_BG"
            answer = AskText("Highest lag order to test? (12 for monthly data checks a year)", "1")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "1" Then opt2 = answer
            sizeArg = answer
        Case "McX_RESET"
            answer = AskText("Highest power of the fitted values? (3 = squares and cubes)", "3")
            If Len(answer) = 0 Then Exit Sub
            If answer <> "3" Then opt2 = answer
    End Select

    size = modMonteCarlo.McDiagSize(itemId, n, k, sizeArg)
    Set target = AskTarget("Where should the " & LCase$(title) & " block go?" & vbCrLf & vbCrLf & _
                           BlockSize(CLng(size(0)), CLng(size(1))))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, CLng(size(0)), CLng(size(1))) Then Exit Sub

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array(modMonteCarlo.McDiagFunction(itemId)), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildDiag(itemId, RangeRef(yRange, target) & ", " & RangeRef(xRange, target), _
                                            YXNamesRef(yRange, xRange, target), opt1, opt2, opt3)
    modMonteCarlo.McWriteFormula target, formulaText
    target.Worksheet.Calculate
    AppStateManager.FastModeOff
    If IsError(target.Value2) Then
        Warn "The result came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Usual causes: text or blanks in Y or X, too few rows for the lags or powers asked for, " & _
             "or an X column that is an exact mix of the others. The formula has been left in " & _
             target.Address(False, False) & "."
        Exit Sub
    End If
    MsgBox title & " written to " & target.Address(False, False) & "." & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' --- bootstrap (v0.8) ---------------------------------------------------------

' The three Insert Bootstrap buttons share this callback.
Public Sub McPickBootstrap(control As IRibbonControl)
    Select Case control.id
        Case "McB_Dist": BootDistribution
        Case "McB_CI": BootInterval
        Case "McB_Regress": BootRegression
    End Select
End Sub

' A selection, widened to the whole spilled result when it is part of one.
Private Function PickRange(ByVal prompt As String) As Range
    Dim rg As Range, anchor As Range, startAt As String
    If TypeName(Selection) = "Range" Then startAt = Selection.Address(External:=False)
    On Error Resume Next
    Set rg = Application.InputBox(prompt:=prompt, title:=DIALOG_TITLE, Default:=startAt, Type:=8)
    On Error GoTo 0
    If rg Is Nothing Then Exit Function
    Set anchor = modMonteCarlo.McSpillAnchor(rg)
    If anchor.HasSpill And rg.Cells.count = 1 Then
        Set PickRange = anchor.SpillingToRange
    Else
        Set PickRange = rg
    End If
End Function

' Asks which statistic to bootstrap; returns its LAMBDA text ("" on Cancel or a
' typo, already said) and a short label for titles.
Private Function AskStatistic(ByRef label As String) As String
    Dim answer As String
    answer = AskText("Which statistic of each resample?" & vbCrLf & vbCrLf & _
                     "mean, median, stdev, a percentile such as p5 or p95," & vbCrLf & _
                     "return = last / first - 1 of the first column (a path's return - Benninga)," & vbCrLf & _
                     "or any formula of s, the resampled data, e.g. AVERAGE(s) / STDEV.S(s)", "mean")
    If Len(answer) = 0 Then Exit Function
    AskStatistic = modMonteCarlo.McBootStatistic(answer, label)
    If Len(AskStatistic) = 0 Then
        Warn "Type mean, median, stdev, pNN (e.g. p95), return, or a formula of s such as MEDIAN(s)."
    End If
End Function

Private Function AskWhole(ByVal prompt As String, ByVal defaultText As String, ByRef value As Long) As Boolean
    Dim answer As String
    answer = AskText(prompt, defaultText)
    If Len(answer) = 0 Then Exit Function
    If Not IsNumeric(answer) Then
        Warn "Type a whole number."
        Exit Function
    End If
    If CDbl(answer) < 1 Or CDbl(answer) <> Int(CDbl(answer)) Then
        Warn "Type a whole number of 1 or more."
        Exit Function
    End If
    value = CLng(answer)
    AskWhole = True
End Function

' The bootstrap distribution of a statistic - one value per resample - and its
' histogram beside it (the fx.RiskChartHist block and the outcome histogram).
Private Sub BootDistribution()
    Dim wb As Workbook, ws As Worksheet
    Dim data As Range, target As Range, histCell As Range
    Dim statText As String, label As String, answer As String, formulaText As String, histFormula As String
    Dim blockText As String, replaceText As String, columnsText As String, ref As String
    Dim trials As Long, b As Long, added As Long, histRows As Long
    Dim fromVer As String, why As String

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    Set data = PickRange("Select the DATA - rows are observations, one or more columns" & vbCrLf & _
                         "(a table of history, or any cell of a spilled result).")
    If data Is Nothing Then Exit Sub
    If data.rows.count < 3 Then
        Warn "Select at least three rows."
        Exit Sub
    End If
    statText = AskStatistic(label)
    If Len(statText) = 0 Then Exit Sub
    If Not AskWhole("How many resamples (trials)?", "1000", trials) Then Exit Sub

    answer = AskText("How should the rows be drawn?" & vbCrLf & vbCrLf & _
                     "resample = rows with replacement (the classic bootstrap)" & vbCrLf & _
                     "blocks = runs of consecutive rows, keeping short-range dependence in a time series" & vbCrLf & _
                     "shuffle = every row once, in random order (Benninga) - only for statistics that " & _
                     "depend on the ORDER, such as a path's return", IIf(LCase$(label) Like "return*", "shuffle", "resample"))
    If Len(answer) = 0 Then Exit Sub
    Select Case LCase$(answer)
        Case "resample"
        Case "blocks"
            If Not AskWhole("Block length (rows)?", "5", b) Then Exit Sub
            blockText = CStr(b)
        Case "shuffle"
            replaceText = "FALSE"
            If data.Columns.count > 1 Then
                Select Case MsgBox("Shuffle each column on its own, as Benninga does?" & vbCrLf & vbCrLf & _
                                   "Yes: each column in its own order - breaks the links between them." & vbCrLf & _
                                   "No: whole rows together - keeps them.", vbYesNoCancel + vbQuestion, DIALOG_TITLE)
                    Case vbCancel: Exit Sub
                    Case vbYes: columnsText = """Independent"""
                End Select
            End If
        Case Else
            Warn "Type resample, blocks or shuffle."
            Exit Sub
    End Select

    histRows = modMonteCarlo.MC_CHART_HEAD_ROWS + modMonteCarlo.MC_CHART_BINS
    Set target = AskTarget("Where should the bootstrap values go?" & vbCrLf & vbCrLf & _
                           BlockSize(trials, 1) & " Its histogram data (" & histRows & " x " & _
                           modMonteCarlo.MC_CHART_HIST_COLS & ") goes two columns to the right, the chart beyond it.")
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, trials, 1) Then Exit Sub
    Set histCell = target.offset(0, 2)
    If Not TargetIsClear(histCell, histRows, modMonteCarlo.MC_CHART_HIST_COLS) Then Exit Sub
    Set ws = target.Worksheet

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskBootstrap", "fx.RiskChartHist"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = "=" & Mid$(modMonteCarlo.McBuildBootstrap(RangeRef(data, target), statText, CStr(trials), _
                                                          blockText, replaceText, columnsText), 2)
    modMonteCarlo.McWriteFormula target, formulaText
    ws.Calculate
    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The bootstrap came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Check that the data are numbers and that the statistic works on them, e.g. try it on " & _
             "the data itself. The formula has been left in " & target.Address(False, False) & "."
        Exit Sub
    End If
    ref = target.Cells(1, 1).Address & "#"
    histFormula = "=" & modMonteCarlo.McFunctionName("fx.RiskChartHist") & "(" & ref & ", , , , ""Bootstrap " & _
                  Replace(label, """", """""") & """)"
    modMonteCarlo.McWriteFormula histCell, histFormula
    ws.Calculate
    If Not IsError(histCell.Value2) Then
        modMonteCarloCharts.McDrawOutcomeHistogram ws, histCell, modMonteCarlo.MC_CHART_MARKS, _
            histCell.offset(0, modMonteCarlo.MC_CHART_HIST_COLS + 1).Left, histCell.top
    End If
    AppStateManager.FastModeOff

    MsgBox "Bootstrap distribution of the " & label & " written to " & target.Address(False, False) & _
           ", with its histogram." & vbCrLf & vbCrLf & formulaText & vbCrLf & vbCrLf & _
           "Its 1% Value at Risk (for a return or P&L):" & vbCrLf & _
           "   =" & modMonteCarlo.McFunctionName("fx.RiskVaR") & "(" & target.Address(False, False) & "#, 0.99)" & _
           vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' A bootstrap confidence interval for a statistic: a 12 x 2 block.
Private Sub BootInterval()
    Dim wb As Workbook
    Dim data As Range, target As Range
    Dim statText As String, label As String, answer As String, formulaText As String
    Dim levelText As String, methText As String, trialsText As String
    Dim trials As Long, added As Long
    Dim fromVer As String, why As String

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    Set data = PickRange("Select the DATA - rows are observations, one or more columns.")
    If data Is Nothing Then Exit Sub
    If data.rows.count < 3 Then
        Warn "Select at least three rows."
        Exit Sub
    End If
    statText = AskStatistic(label)
    If Len(statText) = 0 Then Exit Sub
    answer = AskText("Confidence level?", "0.95")
    If Len(answer) = 0 Then Exit Sub
    If answer <> "0.95" Then levelText = answer
    answer = AskText("Which interval?" & vbCrLf & vbCrLf & _
                     "BCa = bias-corrected and accelerated (the most accurate; the usual choice)" & vbCrLf & _
                     "Percentile = the percentiles of the bootstrap values" & vbCrLf & _
                     "Basic = the percentiles reflected about the estimate", "BCa")
    If Len(answer) = 0 Then Exit Sub
    If UCase$(answer) <> "BCA" Then methText = """" & answer & """"
    If Not AskWhole("How many resamples? (2000 or more for BCa far in the tails)", "1000", trials) Then Exit Sub
    If trials <> 1000 Then trialsText = CStr(trials)

    Set target = AskTarget("Where should the interval go?" & vbCrLf & vbCrLf & BlockSize(12, 2))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, 12, 2) Then Exit Sub

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskBootstrapCI"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildFitCall("fx.RiskBootstrapCI", Array(RangeRef(data, target), statText, _
                      levelText, methText, trialsText, "", "", "", """" & Replace(label, """", """""") & """"))
    modMonteCarlo.McWriteFormula target, formulaText
    target.Worksheet.Calculate
    AppStateManager.FastModeOff
    If IsError(target.Value2) Then
        Warn "The interval came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Check that the data are numbers and the statistic works on them. The formula has been " & _
             "left in " & target.Address(False, False) & "."
        Exit Sub
    End If
    MsgBox "Bootstrap interval for the " & label & " written to " & target.Address(False, False) & "." & _
           vbCrLf & vbCrLf & formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' Bootstrap standard errors and intervals for a regression's coefficients.
Private Sub BootRegression()
    Dim wb As Workbook
    Dim yRange As Range, xRange As Range, target As Range
    Dim answer As String, formulaText As String, methText As String, levelText As String, trialsText As String
    Dim trials As Long, added As Long, nRows As Long
    Dim fromVer As String, why As String

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    If Not PickYX(yRange, xRange) Then Exit Sub
    answer = AskText("Resample what?" & vbCrLf & vbCrLf & _
                     "Pairs = whole rows (y, x) - robust when the spread changes with x (the usual choice)" & vbCrLf & _
                     "Residuals = keep X, resample the residuals - when the linear model is right", "Pairs")
    If Len(answer) = 0 Then Exit Sub
    If UCase$(answer) <> "PAIRS" Then methText = """" & answer & """"
    answer = AskText("Confidence level of the intervals?", "0.95")
    If Len(answer) = 0 Then Exit Sub
    If answer <> "0.95" Then levelText = answer
    If Not AskWhole("How many resamples?", "1000", trials) Then Exit Sub
    If trials <> 1000 Then trialsText = CStr(trials)

    nRows = xRange.Columns.count + 3
    Set target = AskTarget("Where should the bootstrap regression go?" & vbCrLf & vbCrLf & BlockSize(nRows, 5))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, 5) Then Exit Sub

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskBootstrapRegress"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildFitCall("fx.RiskBootstrapRegress", _
                      Array(RangeRef(yRange, target), RangeRef(xRange, target), methText, levelText, trialsText))
    modMonteCarlo.McWriteFormula target, formulaText
    target.Worksheet.Calculate
    AppStateManager.FastModeOff
    If IsError(target.Value2) Then
        Warn "The result came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Check Y and X for text or blanks. The formula has been left in " & target.Address(False, False) & "."
        Exit Sub
    End If
    MsgBox "Bootstrap regression written to " & target.Address(False, False) & "." & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub


' --- portfolio (v0.8) ---------------------------------------------------------

' The four Insert Portfolio buttons share this callback.
Public Sub McPickPortfolio(control As IRibbonControl)
    Dim wb As Workbook, ws As Worksheet
    Dim returns As Range, market As Range, means As Range, cov As Range, weights As Range, target As Range
    Dim answer As String, formulaText As String, namesRef As String, methText As String, shrinkText As String
    Dim rfText As String, pointsText As String, marketRef As String
    Dim k As Long, points As Long, added As Long
    Dim size As Variant
    Dim fromVer As String, why As String

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    points = 50

    If control.id = "McP_Cov" Then
        Set returns = PickRange("Select the RETURNS - one asset per column, one period per row" & vbCrLf & _
                                "(a header row above names the assets).")
        If returns Is Nothing Then Exit Sub
        k = returns.Columns.count
        If k < 2 Or returns.rows.count < 3 Then
            Warn "Select at least two assets (columns) and three periods (rows)."
            Exit Sub
        End If
        answer = AskText("Which estimate? (Benninga, ch. 10)" & vbCrLf & vbCrLf & _
                         "Sample = the sample covariance" & vbCrLf & _
                         "SingleIndex = covariances through a market index (asks for the market returns)" & vbCrLf & _
                         "ConstantCorr = one average correlation for every pair" & vbCrLf & _
                         "Shrink = the sample pulled toward its diagonal", "Sample")
        If Len(answer) = 0 Then Exit Sub
        If UCase$(answer) <> "SAMPLE" Then methText = """" & answer & """"
        If UCase$(answer) = "SINGLEINDEX" Then
            Set market = PickRange("Select the MARKET returns - one column, the same rows as the assets.")
            If market Is Nothing Then Exit Sub
            If market.rows.count <> returns.rows.count Or market.Columns.count <> 1 Then
                Warn "The market returns must be one column with the same rows as the assets."
                Exit Sub
            End If
        ElseIf UCase$(answer) = "SHRINK" Then
            shrinkText = AskText("Weight on the sample matrix, 0 to 1? (the rest goes to its diagonal)", "0.5")
            If Len(shrinkText) = 0 Then Exit Sub
            If shrinkText = "0.5" Then shrinkText = ""
        End If
    Else
        If control.id = "McP_Mix" Then
            Set weights = PickRange("Select the portfolio WEIGHTS - one per asset (a row or a column).")
            If weights Is Nothing Then Exit Sub
        End If
        Set means = PickRange("Select the EXPECTED RETURNS - one per asset (a row or a column).")
        If means Is Nothing Then Exit Sub
        k = means.Cells.count
        Set cov = PickRange("Select the " & k & " x " & k & " COVARIANCE matrix - the numbers only.")
        If cov Is Nothing Then Exit Sub
        If k < 2 Or cov.rows.count <> k Or cov.Columns.count <> k Then
            Warn "The covariance matrix must be " & k & " x " & k & ", one row and column per asset."
            Exit Sub
        End If
        If control.id = "McP_Mix" Then
            If weights.Cells.count <> k Then
                Warn "Select one weight per asset: " & k & " cells."
                Exit Sub
            End If
        Else
            rfText = AskText("Risk-free rate? (none = no tangency portfolio or capital market line)", "none")
            If Len(rfText) = 0 Then Exit Sub
            If LCase$(rfText) = "none" Then rfText = ""
            If control.id = "McP_Frontier" Then
                If Not AskWhole("Points along the frontier? (at least " & k + 4 & ")", "50", points) Then Exit Sub
                If points < k + 4 Then
                    Warn "Use at least " & k + 4 & " points: the assets and portfolios are listed beside them."
                    Exit Sub
                End If
                If points <> 50 Then pointsText = CStr(points)
            End If
        End If
    End If

    size = modMonteCarlo.McPortSize(control.id, k, points)
    Set target = AskTarget("Where should the result go?" & vbCrLf & vbCrLf & _
                           BlockSize(CLng(size(0)), CLng(size(1))) & _
                           IIf(control.id = "McP_Frontier", " The chart is placed to the right.", ""))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, CLng(size(0)), CLng(size(1))) Then Exit Sub
    Set ws = target.Worksheet

    ' Asset names: a header row above a row or column of returns (or above the means
    ' when they are a row), or the column to the left of means in a column.
    Select Case control.id
        Case "McP_Cov"
            If returns.Row > 1 Then
                If Application.WorksheetFunction.CountA(returns.rows(1).offset(-1, 0)) = k Then _
                    namesRef = RangeRef(returns.rows(1).offset(-1, 0), target)
            End If
            If Not market Is Nothing Then marketRef = RangeRef(market, target)
            formulaText = modMonteCarlo.McBuildFitCall("fx.RiskCovEstimate", _
                              Array(RangeRef(returns, target), methText, marketRef, shrinkText, namesRef))
        Case Else
            If means.rows.count = 1 And means.Row > 1 Then
                If Application.WorksheetFunction.CountA(means.offset(-1, 0)) = k Then namesRef = RangeRef(means.offset(-1, 0), target)
            ElseIf means.Columns.count = 1 And means.Column > 1 Then
                If Application.WorksheetFunction.CountA(means.offset(0, -1)) = k Then namesRef = RangeRef(means.offset(0, -1), target)
            End If
            Select Case control.id
                Case "McP_Eff"
                    formulaText = modMonteCarlo.McBuildFitCall("fx.RiskEfficientPortfolios", _
                                      Array(RangeRef(means, target), RangeRef(cov, target), rfText, namesRef))
                Case "McP_Frontier"
                    formulaText = modMonteCarlo.McBuildFitCall("fx.RiskFrontier", _
                                      Array(RangeRef(means, target), RangeRef(cov, target), rfText, pointsText, namesRef))
                Case "McP_Mix"
                    formulaText = modMonteCarlo.McBuildFitCall("fx.RiskPortfolio", _
                                      Array(RangeRef(weights, target), RangeRef(means, target), RangeRef(cov, target)))
            End Select
    End Select

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array(modMonteCarlo.McPortFunction(control.id)), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    modMonteCarlo.McWriteFormula target, formulaText
    ws.Calculate
    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The result came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Usual causes: text or blanks in the inputs, or a covariance matrix that is not positive " & _
             "definite (an asset that is an exact mix of others). The formula has been left in " & _
             target.Address(False, False) & "."
        Exit Sub
    End If
    If control.id = "McP_Frontier" Then
        modMonteCarloCharts.McDrawFrontier ws, target, k, target.offset(0, 8).Left, target.top
    End If
    AppStateManager.FastModeOff
    MsgBox "Written to " & target.Address(False, False) & "." & vbCrLf & vbCrLf & formulaText & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

Private Function JoinRefs(ByVal c As Collection) As String
    Dim v As Variant
    For Each v In c
        If Len(JoinRefs) > 0 Then JoinRefs = JoinRefs & ", "
        JoinRefs = JoinRefs & CStr(v)
    Next v
End Function

Public Sub McInsertStats(control As IRibbonControl)
    InsertFromSelection "fx.RiskStats", modMonteCarlo.MC_STATS_ROWS, _
        "Select the simulated values first - any cell of the spilled result will do.", True
End Sub

Public Sub McInsertStatsDetail(control As IRibbonControl)
    InsertFromSelection "fx.RiskStatsDetail", modMonteCarlo.MC_STATS_DETAIL_ROWS, _
        "Select the simulated values first - any cell of the spilled result will do.", True
End Sub

Public Sub McInsertVariablesTable(control As IRibbonControl)
    InsertVariablesTable "fx.RiskVariablesTable", modMonteCarlo.MC_STATS_ROWS
End Sub

Public Sub McInsertVariablesTableDetail(control As IRibbonControl)
    InsertVariablesTable "fx.RiskVariablesTableDetail", modMonteCarlo.MC_STATS_DETAIL_ROWS
End Sub

Public Sub McInsertHistogram(control As IRibbonControl)
    InsertFromSelection "fx.RiskHist", modMonteCarlo.MC_HIST_ROWS, _
        "Select the simulated values first - any cell of the spilled result will do.", True
End Sub

' --- the three charts --------------------------------------------------------
'
' Each writes its data block(s) with a LAMBDA, then draws a native chart that
' reads them. The data stays live; so does the chart. The drawing itself is in
' modMonteCarloCharts.

Public Sub McChartHistogram(control As IRibbonControl)
    InsertDistributionChart False
End Sub

Public Sub McChartSCurve(control As IRibbonControl)
    InsertDistributionChart True
End Sub

' Fan chart for a block of paths from a time-series simulator. Asks for the
' band (default P10 to P90) and an optional starting value for period 0, writes
' the fx.RiskChartFan block, and draws the chart beside it.
Public Sub McChartFan(control As IRibbonControl)
    Dim wb As Workbook, ws As Worksheet
    Dim source As Range, anchor As Range, target As Range
    Dim ref As String, outName As String, formulaText As String
    Dim loText As String, hiText As String, startText As String, planText As String, labelText As String
    Dim nPeriods As Long, nRows As Long, added As Long
    Dim lo As Double, hi As Double

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    If Not modXLEdgeHelpers.GetSelectionRange(source, True, DIALOG_TITLE) Then Exit Sub
    If source Is Nothing Then
        Warn "Select the simulated paths first - any cell of the spilled block will do."
        Exit Sub
    End If
    Set anchor = modMonteCarlo.McSpillAnchor(source)
    If anchor.HasSpill Then
        nPeriods = anchor.SpillingToRange.Columns.count
    Else
        nPeriods = source.Columns.count
    End If
    If nPeriods < 2 Then
        Warn "A fan chart needs paths over several periods - a block with one row per trial " & _
             "and one column per period, such as a time-series simulator spills."
        Exit Sub
    End If
    outName = modMonteCarlo.McResultName(anchor)

    loText = AskText("The band's LOWER percentile, between 0 and 1?" & vbCrLf & vbCrLf & _
                     "0.1 draws the band from P10.", "0.1")
    If Len(loText) = 0 Then Exit Sub
    hiText = AskText("The band's UPPER percentile, between 0 and 1?" & vbCrLf & vbCrLf & _
                     "0.9 draws the band up to P90.", "0.9")
    If Len(hiText) = 0 Then Exit Sub
    If Not IsNumeric(loText) Or Not IsNumeric(hiText) Then
        Warn "The percentiles must be numbers between 0 and 1, such as 0.1 and 0.9."
        Exit Sub
    End If
    lo = CDbl(loText)
    hi = CDbl(hiText)
    If lo < 0 Or hi > 1 Or lo >= hi Then
        Warn "The lower percentile must be below the upper one, both between 0 and 1."
        Exit Sub
    End If
    startText = AskText("A starting value to show as period 0, so the fan opens from a point?" & _
                        vbCrLf & vbCrLf & "Type a number or a cell address, or leave none.", "none")
    If Len(startText) = 0 Then Exit Sub
    If LCase$(startText) = "none" Then startText = ""
    planText = AskRangeOrNone("Your single-number forecast - the plan - to draw against the band?" & _
                              vbCrLf & vbCrLf & "Select its " & nPeriods & " values (a row or a column), " & _
                              "or type none.")
    If planText = vbNullChar Then Exit Sub
    labelText = AskRangeOrNone("Labels for the periods, such as dates or month names?" & _
                               vbCrLf & vbCrLf & "Select " & nPeriods & " cells, or type none to " & _
                               "number them 1, 2, 3 ...")
    If labelText = vbNullChar Then Exit Sub

    nRows = modMonteCarlo.MC_FAN_HEAD_ROWS + nPeriods + IIf(Len(startText) > 0, 1, 0)
    Set target = AskTarget("Where should the fan data go?" & vbCrLf & vbCrLf & _
                           BlockSize(nRows, modMonteCarlo.MC_FAN_COLS) & _
                           " The title, a header, then one row per period. The chart is placed to the right.")
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, modMonteCarlo.MC_FAN_COLS) Then Exit Sub
    Set ws = target.Worksheet

    ref = modMonteCarlo.McSpillReference(anchor, target)
    If Len(ref) = 0 Then ref = source.Address(External:=(source.Worksheet.name <> ws.name))

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskChartFan"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = "=" & modMonteCarlo.McFunctionName("fx.RiskChartFan") & "(" & ref & ", " & _
                  NumText(lo) & ", " & NumText(hi) & ", " & _
                  modMonteCarlo.McLabelFragment(anchor, target) & ", " & startText & ", " & _
                  planText & ", " & labelText
    ' Drop trailing empty arguments: "(..., $B$1, , , " -> "(..., $B$1".
    Do While Right$(formulaText, 1) = "," Or Right$(formulaText, 1) = " "
        formulaText = Left$(formulaText, Len(formulaText) - 1)
    Loop
    formulaText = formulaText & ")"
    modMonteCarlo.McWriteFormula target, formulaText
    ws.Calculate
    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The fan data came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "Check that the selection is a block of numbers with at least two trials. " & _
             "The formula has been left in " & target.Address(False, False) & " so you can inspect it."
        Exit Sub
    End If
    modMonteCarloCharts.McDrawFan ws, target, Len(planText) > 0, _
                                  target.offset(0, modMonteCarlo.MC_FAN_COLS + 1).Left, target.top
    AppStateManager.FastModeOff

    MsgBox "Fan chart for " & outName & " written, with the chart beside the data." & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & _
           "To change the band, edit its two percentiles in the formula in " & _
           target.Address(False, False) & " - the band, the headers and the legend follow. " & _
           "Keep the data where it is: deleting it breaks the chart." & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), _
           vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' A range the user selects, as a sheet-qualified address, or "" for none.
' Returns vbNullChar on Cancel. Type:=0 accepts a selection or typed text.
Private Function AskRangeOrNone(ByVal prompt As String) As String
    Dim v As Variant
    On Error Resume Next
    v = Application.InputBox(prompt:=prompt, title:=DIALOG_TITLE, Default:="none", Type:=0)
    On Error GoTo 0
    If VarType(v) = vbBoolean Then
        AskRangeOrNone = vbNullChar
    ElseIf modMonteCarlo.McIsNone(CStr(v)) Then
        AskRangeOrNone = ""
    Else
        AskRangeOrNone = modMonteCarlo.McArgText(CStr(v))
    End If
End Function

' A number as formula text: Str$ always writes a "." decimal point.
Private Function NumText(ByVal v As Double) As String
    NumText = Trim$(Str$(v))
    If Left$(NumText, 1) = "." Then NumText = "0" & NumText
End Function

' Select the output, then Ctrl-click the inputs. Every input's trials must line
' up with the output's, trial for trial - which they do when they come from
' the same model and trial count.
Public Sub McChartTornado(control As IRibbonControl)
    Dim wb As Workbook, ws As Worksheet
    Dim source As Range, picked As Range, area As Range, anchor As Range, outAnchor As Range
    Dim target As Range
    Dim inRefs As New Collection, labels As New Collection, seen As New Collection
    Dim outRef As String, outName As String, formulaText As String, key As String
    Dim nIn As Long, nCols As Long, added As Long
    Dim useRank As Boolean
    Dim answer As VbMsgBoxResult

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    If Not modXLEdgeHelpers.GetSelectionRange(source, True, DIALOG_TITLE) Then Exit Sub
    If source Is Nothing Then
        Warn "Select the OUTPUT's simulated values first - any cell of its spilled result will do."
        Exit Sub
    End If
    Set outAnchor = modMonteCarlo.McSpillAnchor(source)
    outName = modMonteCarlo.McResultName(outAnchor)

    On Error Resume Next
    Set picked = Application.InputBox( _
        prompt:="Output: " & outName & vbCrLf & vbCrLf & _
                "Now select the INPUTS - any cell of each input's spilled trials." & vbCrLf & _
                "Hold Ctrl to pick several.", _
        title:=DIALOG_TITLE, Type:=8)
    On Error GoTo Oops
    If picked Is Nothing Then Exit Sub

    For Each area In picked.Areas
        Set anchor = modMonteCarlo.McSpillAnchor(area)
        key = anchor.Worksheet.name & "!" & anchor.Address
        If anchor.Address(External:=True) <> outAnchor.Address(External:=True) And Not InCollection(seen, key) Then
            seen.Add key, key
            nIn = nIn + 1
        End If
    Next area
    If nIn = 0 Then
        Warn "No inputs were selected, other than the output itself."
        Exit Sub
    End If

    answer = MsgBox("How should the tornado measure each input's effect?" & vbCrLf & vbCrLf & _
                    "Yes:  swing - the output's mean when the input is in its lowest 10% " & _
                    "versus its highest 10%, in the output's own units." & vbCrLf & vbCrLf & _
                    "No:   rank correlation with the output, from -1 to +1.", _
                    vbYesNoCancel + vbQuestion, DIALOG_TITLE)
    If answer = vbCancel Then Exit Sub
    useRank = (answer = vbNo)
    nCols = IIf(useRank, 4, 7)

    Set target = AskTarget("Where should the tornado data go?" & vbCrLf & vbCrLf & _
                           "It is a " & nCols & "-column block, " & _
                           RowsText(modMonteCarlo.MC_CHART_TITLE_ROWS + nIn + 1) & _
                           " deep. The chart is placed to its right.")
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, modMonteCarlo.MC_CHART_TITLE_ROWS + nIn + 1, nCols) Then Exit Sub
    Set ws = target.Worksheet

    ' Refs are built only now, because whether they need a sheet name depends
    ' on where the result lands.
    Set seen = New Collection
    For Each area In picked.Areas
        Set anchor = modMonteCarlo.McSpillAnchor(area)
        key = anchor.Worksheet.name & "!" & anchor.Address
        If anchor.Address(External:=True) <> outAnchor.Address(External:=True) And Not InCollection(seen, key) Then
            seen.Add key, key
            inRefs.Add modMonteCarlo.McSpillReference(anchor, target)
            labels.Add modMonteCarlo.McLabelFragment(anchor, target)
        End If
    Next area
    outRef = modMonteCarlo.McSpillReference(outAnchor, target)

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskTornado"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildTornado(outRef, inRefs, labels, useRank, _
                                               modMonteCarlo.McLabelFragment(outAnchor, target))
    modMonteCarlo.McWriteFormula target, formulaText
    ws.Calculate
    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The tornado data came back as " & target.text & "." & vbCrLf & vbCrLf & _
             "The usual cause is inputs with a different number of trials from the output. " & _
             "The formula has been left in " & target.Address(False, False) & " so you can inspect it."
        Exit Sub
    End If
    modMonteCarloCharts.McDrawTornado ws, target, target.offset(modMonteCarlo.MC_CHART_TITLE_ROWS, 0), _
        nIn, IIf(useRank, "rank", "swing"), target.offset(0, nCols + 1).Left, target.top
    AppStateManager.FastModeOff

    MsgBox "Tornado for " & outName & " written to " & target.Address(False, False) & _
           ", with the chart beside it." & vbCrLf & vbCrLf & formulaText & vbCrLf & vbCrLf & _
           "The chart reads the block, so it redraws whenever the model changes. " & _
           "Rename an input's header cell and its bar is renamed too; the title " & _
           "follows the output's header cell." & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), _
           vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' VaR, CVaR and ES as one labeled block. Asks for the confidence level and
' for which way round the trials are, since both change the answer.
Public Sub McInsertRiskMeasures(control As IRibbonControl)
    Dim wb As Workbook
    Dim source As Range, target As Range
    Dim ref As String, formulaText As String, answer As String
    Dim conf As Double
    Dim lossesPositive As Boolean
    Dim added As Long
    Dim sign As VbMsgBoxResult

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub

    If Not modXLEdgeHelpers.GetSelectionRange(source, True, DIALOG_TITLE) Then Exit Sub
    If source Is Nothing Then
        Warn "Select the simulated values first - any cell of the spilled result will do."
        Exit Sub
    End If

    answer = AskText("Confidence level, between 0 and 1?", "0.95")
    If Len(answer) = 0 Then Exit Sub
    If Not IsNumeric(answer) Then
        Warn "The confidence level must be a number between 0 and 1, such as 0.95."
        Exit Sub
    End If
    conf = CDbl(answer)
    If conf <= 0 Or conf >= 1 Then
        Warn "The confidence level must be between 0 and 1, such as 0.95 or 0.99."
        Exit Sub
    End If

    sign = MsgBox("Are these trials profit and loss - gains positive, losses negative?" & vbCrLf & vbCrLf & _
                  "Yes:  P&L. The loss tail is the low end." & vbCrLf & _
                  "No:   loss amounts. The loss tail is the high end." & vbCrLf & vbCrLf & _
                  "Either way the results are reported as positive losses.", _
                  vbYesNoCancel + vbQuestion, DIALOG_TITLE)
    If sign = vbCancel Then Exit Sub
    lossesPositive = (sign = vbNo)

    Set target = AskTarget("Where should the result go?" & vbCrLf & vbCrLf & _
                           BlockSize(modMonteCarlo.MC_RISK_ROWS, 2))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, modMonteCarlo.MC_RISK_ROWS, 2) Then Exit Sub

    ref = modMonteCarlo.McSpillReference(source, target)
    If Len(ref) = 0 Then
        Warn "Select the simulated values first - any cell of the spilled result will do."
        Exit Sub
    End If

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskMeasures"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildRiskBlock(ref, conf, lossesPositive, _
        modMonteCarlo.McLabelFragment(modMonteCarlo.McSpillAnchor(source), target))
    modMonteCarlo.McWriteFormula target, formulaText
    AppStateManager.FastModeOff

    MsgBox "Written to " & target.Cells(1, 1).Address(False, False) & ":" & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

Public Sub McInstallLibrary(control As IRibbonControl)
    Dim wb As Workbook
    Dim used As Collection
    Dim Failed As New Collection, wrapped As New Collection
    Dim added As Long
    Dim msg As String, fromVer As String, why As String
    Dim answer As VbMsgBoxResult

    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    If Not modMonteCarlo.McBundleReady(why) Then
        Warn why
        Exit Sub
    End If

    answer = MsgBox("Which Monte Carlo and statistical functions should go into " & wb.name & "?" & vbCrLf & vbCrLf & _
                    "Yes:  only the ones this workbook's formulas use, with what they depend on. " & _
                    "Also repairs a workbook showing #NAME? for a Monte Carlo function." & vbCrLf & vbCrLf & _
                    "No:   the full library (" & modMonteCarlo.McBundleCount() & " functions), " & _
                    "for writing formulas by hand.", _
                    vbYesNoCancel + vbQuestion, DIALOG_TITLE)
    If answer = vbCancel Then Exit Sub

    AppStateManager.FastModeOn
    If answer = vbYes Then
        Set used = modMonteCarlo.McNamesUsedIn(wb)
        If used.count = 0 Then
            AppStateManager.FastModeOff
            MsgBox "No formula in " & wb.name & " uses a Monte Carlo function yet, so there is " & _
                   "nothing to install." & vbCrLf & vbCrLf & _
                   "Inserting a distribution installs what it needs automatically.", _
                   vbInformation, DIALOG_TITLE
            Exit Sub
        End If
        If Not modMonteCarlo.McEnsureFunctions(wb, used, added, fromVer, why) Then
            AppStateManager.FastModeOff
            Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
            Exit Sub
        End If
        AppStateManager.FastModeOff
        msg = "This workbook's formulas use " & used.count & " Monte Carlo function" & _
              IIf(used.count = 1, "", "s") & "." & vbCrLf & vbCrLf & _
              IIf(added = 0 And Len(fromVer) = 0, "All of them, and everything they depend on, " & _
                  "were already installed.", InstallNote(added, fromVer))
    Else
        added = modMonteCarlo.McInstallAll(wb, Failed, wrapped)
        AppStateManager.FastModeOff
        msg = added & " Monte Carlo functions are now in " & wb.name & "." & vbCrLf & vbCrLf & _
              "They are ordinary defined names, so this workbook will keep calculating " & _
              "on a machine with no add-ins at all."
        If Failed.count > 0 Then msg = msg & vbCrLf & vbCrLf & _
              Failed.count & " could not be added." & NameList(Failed)
        If wrapped.count > 0 Then msg = msg & vbCrLf & vbCrLf & _
              "Stored as zero-argument functions, so call them with brackets:" & NameList(wrapped)
    End If

    MsgBox msg, vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub


' --- developer build steps ---------------------------------------------------
'
' Run from the Immediate window while BUILDING the add-in, not from the ribbon:
'
'   McDevRefreshBundle          load MonteCarlo.txt into the bundle; save after
'   McDevRemoveFromLambdaLibrary   one-off: drop the fx.Risk rows from tblAlonzoChurch
'
' Both change the add-in itself, so both confirm first and neither saves.

Public Sub McDevRefreshBundle(Optional ByVal path As String = "")
    Dim n As Long, why As String
    If Len(path) = 0 Then path = modMonteCarlo.MC_SOURCE_PATH
    If Not modMonteCarlo.McLoadBundleFromFile(path, n, why) Then
        Warn why
        Exit Sub
    End If
    MsgBox n & " Monte Carlo functions, version " & modMonteCarlo.MC_LIBRARY_VERSION & _
           ", are now bundled in " & ThisWorkbook.name & "." & vbCrLf & vbCrLf & _
           "Save the add-in to keep them.", vbInformation, DIALOG_TITLE
End Sub

Public Sub McDevRemoveFromLambdaLibrary()
    Dim removed As Long, why As String
    If Not modXLEdgeHelpers.ConfirmDestructive( _
            "Remove every fx.Risk function from XL Edge's own LAMBDA library (tblAlonzoChurch)?" & _
            vbCrLf & vbCrLf & "The Monte Carlo functions are installed from the bundle now, so " & _
            "the library no longer needs them. Nothing else in it is touched.", DIALOG_TITLE) Then
        Exit Sub
    End If
    If Not modMonteCarlo.McRemoveFromLambdaLibrary(removed, why) Then
        Warn why
        Exit Sub
    End If
    MsgBox IIf(removed = 0, "There were no fx.Risk functions in the LAMBDA library.", _
               removed & " fx.Risk functions were removed from the LAMBDA library.") & _
           vbCrLf & vbCrLf & "Save the add-in to keep the change.", vbInformation, DIALOG_TITLE
End Sub


' --- worker for the two histogram charts -------------------------------------

' Both charts read ONE block, written by fx.RiskChartHist: the title, the
' P10 / P50 / P90 lines and the bins in a single spill, so the lines cannot drift
' from the bars and no second block can be overrun. The chart follows the block
' even if the formula's Bins is changed later (see modMonteCarloCharts).
Private Sub InsertDistributionChart(ByVal isSCurve As Boolean)
    Dim wb As Workbook, ws As Worksheet
    Dim source As Range, target As Range
    Dim ref As String, outName As String
    Dim nRows As Long, nCols As Long, added As Long

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub
    If Not modXLEdgeHelpers.GetSelectionRange(source, True, DIALOG_TITLE) Then Exit Sub
    If source Is Nothing Then
        Warn "Select the simulated values first - any cell of the spilled result will do."
        Exit Sub
    End If
    outName = modMonteCarlo.McResultName(modMonteCarlo.McSpillAnchor(source))

    nRows = modMonteCarlo.MC_CHART_HEAD_ROWS + modMonteCarlo.MC_CHART_BINS
    nCols = modMonteCarlo.MC_CHART_HIST_COLS
    Set target = AskTarget("Where should the chart data go?" & vbCrLf & vbCrLf & _
        "It is a " & nCols & "-column block, " & nRows & " rows deep: the title, the P10 / P50 / P90 " & _
        "lines, then " & modMonteCarlo.MC_CHART_BINS & " bins. The chart is placed to the right.")
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, nCols) Then Exit Sub
    Set ws = target.Worksheet

    ref = modMonteCarlo.McSpillReference(source, target)
    If Len(ref) = 0 Then
        Warn "Select the simulated values first - any cell of the spilled result will do."
        Exit Sub
    End If

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array("fx.RiskChartHist"), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If

    ' The fifth argument names the result: the chart title is linked to it.
    modMonteCarlo.McWriteFormula target, "=" & modMonteCarlo.McFunctionName("fx.RiskChartHist") & _
        "(" & ref & ", , , , " & modMonteCarlo.McLabelFragment(modMonteCarlo.McSpillAnchor(source), target) & ")"
    ws.Calculate

    If IsError(target.Value2) Then
        AppStateManager.FastModeOff
        Warn "The chart data came back as an error (" & target.text & ")." & vbCrLf & vbCrLf & _
             "Check that the selection holds numbers, and that they are not all the same value."
        Exit Sub
    End If

    If isSCurve Then
        modMonteCarloCharts.McDrawHistogramSCurve ws, target, target.offset(0, nCols + 1).Left, target.top
    Else
        modMonteCarloCharts.McDrawOutcomeHistogram ws, target, modMonteCarlo.MC_CHART_MARKS, _
            target.offset(0, nCols + 1).Left, target.top
    End If
    AppStateManager.FastModeOff

    MsgBox IIf(isSCurve, "Histogram and S-curve", "Outcome histogram") & " for " & outName & _
           " written, with the chart beside the data." & vbCrLf & vbCrLf & _
           "The chart reads the spilled data, so it redraws whenever the model changes. " & _
           "To change the number of bins, edit the second argument of the formula in " & _
           target.Address(False, False) & " - the chart follows; leave room below for the extra rows. " & _
           "Keep the data where it is: deleting it breaks the chart." & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), _
           vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

Private Function InCollection(ByVal c As Collection, ByVal key As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = c(key)
    InCollection = (Err.Number = 0)
    Err.Clear
End Function


' --- worker for the distribution galleries and the copula menu --------------

' entry is a catalog row: Array(display name, base name, params, item id).
' A copula differs only in its result - several columns of uniforms rather
' than one column of values - so only the size message and closing hint change.
' A time-series simulator likewise: one row per trial, one column per period.
Private Sub InsertDistribution(ByVal entry As Variant, ByVal isCopula As Boolean, _
                               Optional ByVal isTimeSeries As Boolean = False)
    Dim wb As Workbook
    Dim i As Long, vid As Long, added As Long, trials As Long, nCols As Long, nTrailing As Long
    Dim params() As String
    Dim args() As String
    Dim one As String, trialsExpr As String, formulaText As String
    Dim target As Range

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub

    params = Split(CStr(entry(2)), "|")
    ReDim args(LBound(params) To UBound(params))
    For i = LBound(params) To UBound(params)
        one = AskArgument(CStr(entry(0)), params(i), i + 1, UBound(params) + 1)
        If Len(one) = 0 Then Exit Sub
        ' An empty argument - "fx.RiskBeta<lambda>(2, 3, , , ...)" - is how a LAMBDA
        ' sees an optional parameter as omitted.
        If modMonteCarlo.McParamIsOptional(params(i)) And modMonteCarlo.McIsNone(one) Then one = ""
        args(i) = one
        ' Trailing parameters (a copula's Rotation) are written after the tail.
        If modMonteCarlo.McParamIsTrailing(params(i)) Then nTrailing = nTrailing + 1
    Next i

    If modMonteCarlo.McTrialsDefined(wb) Then
        trialsExpr = modMonteCarlo.MC_TRIALS_NAME
    Else
        trials = AskTrials()
        If trials < 1 Then Exit Sub
        trialsExpr = modMonteCarlo.McDefineTrials(wb, trials)
    End If

    trials = modMonteCarlo.McTrialsCount(wb)
    If isTimeSeries Then
        nCols = modMonteCarlo.McTSColumns(params, args)
        If nCols > 0 Then
            Set target = AskTarget("Where should the paths go?" & vbCrLf & vbCrLf & _
                                   "One row per trial, one column per period. " & BlockSize(trials, nCols))
        Else
            Set target = AskTarget("Where should the paths go?" & vbCrLf & vbCrLf & _
                                   "One row per trial (" & RowsText(trials) & "), one column per period.")
        End If
    ElseIf isCopula Then
        nCols = modMonteCarlo.McCopulaColumns(CStr(entry(1)), args)
        If nCols > 0 Then
            Set target = AskTarget("Where should the correlated uniforms go?" & vbCrLf & vbCrLf & _
                                   BlockSize(trials, nCols))
        Else
            Set target = AskTarget("Where should the correlated uniforms go?" & vbCrLf & vbCrLf & _
                                   "It spills one column per variable, " & RowsText(trials) & " deep.")
        End If
    Else
        nCols = 1
        Set target = AskTarget("Where should the trials go?" & vbCrLf & vbCrLf & _
                               "They spill DOWN from the cell you pick, " & RowsText(trials) & _
                               ", so leave room below it.")
    End If
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, trials, nCols) Then Exit Sub

    AppStateManager.FastModeOn

    If Not modMonteCarlo.McEnsureFunctions(wb, Array(CStr(entry(1))), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook, so " & _
             "the formula was not written." & vbCrLf & vbCrLf & why
        Exit Sub
    End If

    vid = modMonteCarlo.McNextVarId(wb)
    formulaText = modMonteCarlo.McBuildCall(CStr(entry(1)), args, trialsExpr, vid, nTrailing)
    modMonteCarlo.McWriteFormula target, formulaText

    AppStateManager.FastModeOff

    MsgBox CStr(entry(0)) & " written to " & target.Cells(1, 1).Address(False, False) & _
           " as VarID " & vid & "." & vbCrLf & vbCrLf & formulaText & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer) & _
           "Trial count comes from " & modMonteCarlo.MC_TRIALS_NAME & _
           ", which you can change in Name Manager." & CopulaHint(isCopula, target) & _
           TimeSeriesHint(isTimeSeries, target), _
           vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub


' --- shared worker for the result helpers -----------------------------------

' nRows is how deep the two-column block will be. The first dialog states it,
' so the user can pick a spot with room and not land on #SPILL!. withName adds
' the result's header cell as the third argument (fx.RiskStats and
' fx.RiskStatsDetail), so the block's name stays live and the LAMBDA never has
' to look above the trials itself.
Private Sub InsertFromSelection(ByVal baseName As String, ByVal nRows As Long, ByVal hint As String, _
                                Optional ByVal withName As Boolean = False)
    Dim wb As Workbook
    Dim source As Range, target As Range
    Dim ref As String, formulaText As String
    Dim added As Long

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub

    If Not modXLEdgeHelpers.GetSelectionRange(source, True, DIALOG_TITLE) Then Exit Sub
    If source Is Nothing Then
        Warn hint
        Exit Sub
    End If

    Set target = AskTarget("Where should the result go?" & vbCrLf & vbCrLf & BlockSize(nRows, 2))
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, 2) Then Exit Sub

    ref = modMonteCarlo.McSpillReference(source, target)
    If Len(ref) = 0 Then
        Warn hint
        Exit Sub
    End If

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array(baseName), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = "=" & modMonteCarlo.McFunctionName(baseName) & "(" & ref & _
                  IIf(withName, ", , " & modMonteCarlo.McLabelFragment(modMonteCarlo.McSpillAnchor(source), target), "") & ")"
    modMonteCarlo.McWriteFormula target, formulaText
    AppStateManager.FastModeOff

    MsgBox "Written to " & target.Cells(1, 1).Address(False, False) & ":" & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub


' --- worker for the two variables tables -------------------------------------

' Ctrl-click any cell of each variable's spilled trials; one column per
' variable, in the order picked, under a single label column. The current
' selection is offered as the starting answer. nRows is the block's depth.
Private Sub InsertVariablesTable(ByVal baseName As String, ByVal nRows As Long)
    Dim wb As Workbook
    Dim picked As Range, area As Range, anchor As Range, target As Range
    Dim refs As New Collection, labels As New Collection, seen As New Collection
    Dim formulaText As String, key As String, startAt As String
    Dim nVars As Long, added As Long

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub

    If TypeName(Selection) = "Range" Then startAt = Selection.Address(External:=False)
    On Error Resume Next
    Set picked = Application.InputBox( _
        prompt:="Select the VARIABLES - any cell of each variable's spilled trials." & vbCrLf & _
                "Hold Ctrl to pick several. Each becomes a column, in the order picked." & vbCrLf & vbCrLf & _
                "Every variable needs the same number of trials.", _
        title:=DIALOG_TITLE, Default:=startAt, Type:=8)
    On Error GoTo Oops
    If picked Is Nothing Then Exit Sub

    For Each area In picked.Areas
        Set anchor = modMonteCarlo.McSpillAnchor(area)
        key = anchor.Worksheet.name & "!" & anchor.Address
        If Not InCollection(seen, key) Then
            seen.Add key, key
            nVars = nVars + 1
        End If
    Next area

    Set target = AskTarget("Where should the table go?" & vbCrLf & vbCrLf & BlockSize(nRows, nVars + 1) & _
                           vbCrLf & "The first column holds the labels, then one column per variable.")
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, nVars + 1) Then Exit Sub

    ' Refs are built only now, because whether they need a sheet name depends
    ' on where the result lands.
    Set seen = New Collection
    For Each area In picked.Areas
        Set anchor = modMonteCarlo.McSpillAnchor(area)
        key = anchor.Worksheet.name & "!" & anchor.Address
        If Not InCollection(seen, key) Then
            seen.Add key, key
            refs.Add modMonteCarlo.McSpillReference(anchor, target)
            labels.Add modMonteCarlo.McLabelFragment(anchor, target)
        End If
    Next area

    AppStateManager.FastModeOn
    If Not modMonteCarlo.McEnsureFunctions(wb, Array(baseName), added, fromVer, why) Then
        AppStateManager.FastModeOff
        Warn "The Monte Carlo functions could not be added to this workbook." & vbCrLf & vbCrLf & why
        Exit Sub
    End If
    formulaText = modMonteCarlo.McBuildVariablesTable(baseName, refs, labels)
    modMonteCarlo.McWriteFormula target, formulaText
    AppStateManager.FastModeOff

    MsgBox nVars & IIf(nVars = 1, " variable", " variables") & " written to " & _
           target.Cells(1, 1).Address(False, False) & ":" & vbCrLf & vbCrLf & _
           formulaText & vbCrLf & vbCrLf & _
           "Rename a variable's header cell and its column heading follows." & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub


' --- prompts -----------------------------------------------------------------

' Type:=0 lets the user either type a number or click a cell, and hands back a
' formula fragment either way.
Private Function AskArgument(ByVal distName As String, ByVal paramName As String, _
                             ByVal n As Long, ByVal total As Long) As String
    Dim v As Variant

    On Error Resume Next
    v = Application.InputBox( _
            prompt:=distName & vbCrLf & vbCrLf & _
                    modMonteCarlo.McParamLabel(paramName) & "   (" & n & " of " & total & ")" & vbCrLf & vbCrLf & _
                    "Type a value, or click a cell to reference it." & _
                    IIf(modMonteCarlo.McParamIsOptional(paramName), _
                        vbCrLf & "Optional: type none to leave it out.", ""), _
            title:=DIALOG_TITLE, Type:=0)
    On Error GoTo 0

    If VarType(v) = vbBoolean Then Exit Function        ' Cancel
    AskArgument = modMonteCarlo.McArgText(CStr(v))
End Function

Private Function AskTrials() As Long
    Dim answer As String

    answer = AskText("How many trials?" & vbCrLf & vbCrLf & _
                     "This is stored as " & modMonteCarlo.MC_TRIALS_NAME & _
                     " and drives every distribution in the workbook, so you " & _
                     "only answer this once.", CStr(modMonteCarlo.MC_DEF_TRIALS))
    If Len(answer) = 0 Then Exit Function
    If Not IsNumeric(answer) Then
        Warn "The trial count must be a whole number."
        Exit Function
    End If
    If CDbl(answer) < 1 Or CDbl(answer) <> Int(CDbl(answer)) Then
        Warn "The trial count must be a whole number of 1 or more."
        Exit Function
    End If
    AskTrials = CLng(answer)
End Function

Private Function AskTarget(ByVal prompt As String) As Range
    Dim rg As Range
    On Error Resume Next
    Set rg = Application.InputBox(prompt:=prompt, title:=DIALOG_TITLE, Type:=8)
    On Error GoTo 0
    Set AskTarget = rg
End Function

' A spilling formula lands on #SPILL! if anything is in its way, and the cause
' is not obvious from the error. So the WHOLE area the result will occupy is
' checked, not just the cell it is written to. rows or cols of 0 means the
' size is unknown, and only the first cell is checked.
'
' Clearing the area is offered, never assumed: the user confirms first, and
' only then are the cells in the way emptied.
Private Function TargetIsClear(ByVal target As Range, ByVal nRows As Long, ByVal nCols As Long) As Boolean
    Dim area As Range
    Dim ws As Worksheet
    Set ws = target.Worksheet

    If nRows < 1 Or nCols < 1 Then
        Set area = target.Cells(1, 1)
    Else
        If target.Row + nRows - 1 > ws.rows.count Or target.Column + nCols - 1 > ws.Columns.count Then
            Warn "There is not room for " & nRows & " rows by " & nCols & " columns below and to the " & _
                 "right of " & target.Cells(1, 1).Address(False, False) & "." & vbCrLf & vbCrLf & _
                 "Pick a cell higher up or further left."
            Exit Function
        End If
        Set area = target.Cells(1, 1).Resize(nRows, nCols)
    End If

    If Application.WorksheetFunction.CountA(area) = 0 Then
        TargetIsClear = True
        Exit Function
    End If
    If Not modXLEdgeHelpers.ConfirmDestructive( _
            area.Address(False, False) & " is not empty, and the result needs all of it " & _
            "or it will show #SPILL!." & vbCrLf & vbCrLf & _
            "Clear " & area.Address(False, False) & " and write the result there?", DIALOG_TITLE) Then
        Exit Function
    End If

    On Error Resume Next
    area.ClearContents
    On Error GoTo 0
    TargetIsClear = (Application.WorksheetFunction.CountA(area) = 0)
    If Not TargetIsClear Then
        Warn "Some of " & area.Address(False, False) & " could not be cleared - it is probably " & _
             "part of another formula's spilled result. Pick a different cell."
    End If
End Function

' "It is a two-column block, 11 rows deep." - the size of a result, in words.
Private Function BlockSize(ByVal nRows As Long, ByVal nCols As Long) As String
    Dim w As String
    Select Case nCols
        Case 1: w = "one-column"
        Case 2: w = "two-column"
        Case Else: w = nCols & "-column"
    End Select
    BlockSize = "It is a " & w & " block, " & RowsText(nRows) & " deep."
End Function

Private Function RowsText(ByVal nRows As Long) As String
    If nRows > 0 Then
        RowsText = Format$(nRows, "#,##0") & " rows"
    Else
        RowsText = "one row per trial"
    End If
End Function

' After a time series is written: how to read one period, with the real address.
Private Function TimeSeriesHint(ByVal isTimeSeries As Boolean, ByVal target As Range) As String
    If Not isTimeSeries Then Exit Function
    TimeSeriesHint = vbCrLf & vbCrLf & "Each row is one path, each column one period. " & _
                     "To summarize the last period:" & vbCrLf & _
                     "   =" & modMonteCarlo.McFunctionName("fx.RiskStats") & "(TAKE(" & _
                     target.Cells(1, 1).Address(False, False) & "#, , -1))"
End Function

' A Fit function: ask for the history and options, size the estimates block,
' then write it. No trial count or VarID - the result is a handful of numbers.
Private Sub InsertTSFit(ByVal entry As Variant)
    Dim wb As Workbook
    Dim i As Long, nRows As Long, added As Long
    Dim params() As String
    Dim args() As String
    Dim one As String, formulaText As String
    Dim target As Range

    Dim fromVer As String, why As String
    On Error GoTo Oops
    If Not HaveWorkbook(wb) Then Exit Sub

    params = Split(CStr(entry(2)), "|")
    ReDim args(LBound(params) To UBound(params))
    For i = LBound(params) To UBound(params)
        one = AskArgument(CStr(entry(0)), params(i), i + 1, UBound(params) + 1)
        If Len(one) = 0 Then Exit Sub
        If modMonteCarlo.McParamIsOptional(params(i)) And modMonteCarlo.McIsNone(one) Then one = ""
        If modMonteCarlo.McParamIsText(params(i)) Then one = modMonteCarlo.McQuoteWord(one)
        If modMonteCarlo.McParamIsBlock(params(i)) Then one = modMonteCarlo.McBlockArg(one)
        args(i) = one
    Next i

    ' v0.9: "EVAL" entries are sized by evaluating the formula, which needs the
    ' functions in the workbook first; the others keep their own sizing rules.
    Dim isEval As Boolean, nCols As Long, sz As Variant, hint As String
    isEval = (CStr(entry(4)) = "EVAL")
    If UBound(entry) >= 5 Then hint = CStr(entry(5))
    formulaText = modMonteCarlo.McBuildFitCall(CStr(entry(1)), args)
    If isEval Then
        AppStateManager.FastModeOn
        If Not modMonteCarlo.McEnsureFunctions(wb, Array(CStr(entry(1))), added, fromVer, why) Then
            AppStateManager.FastModeOff
            Warn "The Monte Carlo functions could not be added to this workbook, so " & _
                 "the formula was not written." & vbCrLf & vbCrLf & why
            Exit Sub
        End If
        AppStateManager.FastModeOff
        sz = modMonteCarlo.McEvalSize(formulaText)
        nRows = CLng(sz(0))
        nCols = CLng(sz(1))
        If nRows > 0 Then
            Set target = AskTarget("Where should the result go?" & vbCrLf & vbCrLf & BlockSize(nRows, nCols))
        Else
            Set target = AskTarget("Where should the result go?" & vbCrLf & vbCrLf & _
                                   "(Its size could not be worked out in advance - the inputs may not suit " & _
                                   "the function. The formula is written anyway so you can inspect it.)")
        End If
    Else
        nRows = modMonteCarlo.McTSFitRows(entry, args)
        Select Case CStr(entry(4))
            Case "SFC": nCols = 4
            Case "SBT": nCols = 6
            Case Else: nCols = 2
        End Select
        If nRows > 0 Then
            Set target = AskTarget("Where should the estimates go?" & vbCrLf & vbCrLf & _
                                   IIf(nCols = 2, "A Parameter / Estimate block. ", "") & BlockSize(nRows, nCols))
        Else
            Set target = AskTarget("Where should the estimates go?" & vbCrLf & vbCrLf & _
                                   "A two-column Parameter / Estimate block.")
        End If
    End If
    If target Is Nothing Then Exit Sub
    If Not TargetIsClear(target, nRows, nCols) Then Exit Sub

    AppStateManager.FastModeOn
    If Not isEval Then                       ' EVAL entries installed theirs before sizing
        If Not modMonteCarlo.McEnsureFunctions(wb, Array(CStr(entry(1))), added, fromVer, why) Then
            AppStateManager.FastModeOff
            Warn "The Monte Carlo functions could not be added to this workbook, so " & _
                 "the formula was not written." & vbCrLf & vbCrLf & why
            Exit Sub
        End If
    End If
    modMonteCarlo.McWriteFormula target, formulaText
    target.Worksheet.Calculate
    AppStateManager.FastModeOff

    If IsError(target.Value2) Then
        If isEval Then
            Warn "The result came back as " & target.text & "." & vbCrLf & vbCrLf & _
                 "Usual causes: a range of the wrong shape (series must be columns of the same " & _
                 "length), text where numbers are needed, too few rows for the lags asked for, or " & _
                 "a Model block selected only in part. The formula has been left in " & _
                 target.Address(False, False) & " so you can inspect it."
        Else
            Warn "The estimates came back as " & target.text & "." & vbCrLf & vbCrLf & _
                 "Usual causes: too short a history, values of 0 or less where prices are " & _
                 "needed, or a series that does not behave like the model (a trending series " & _
                 "has no mean reversion to estimate). The formula has been left in " & _
                 target.Address(False, False) & " so you can inspect it."
        End If
        Exit Sub
    End If
    If Len(hint) = 0 And Not isEval Then hint = "Point the matching simulator's arguments at these cells to " & _
                                                "simulate from the fitted model."
    MsgBox CStr(entry(0)) & " written to " & target.Address(False, False) & "." & vbCrLf & vbCrLf & _
           formulaText & IIf(Len(hint) > 0, vbCrLf & vbCrLf & hint, "") & vbCrLf & vbCrLf & _
           InstallNote(added, fromVer), vbInformation, DIALOG_TITLE
    Exit Sub

Oops:
    AppStateManager.FastModeOff
    ShowError
End Sub

' After a copula is written: how to use it, with the real cell address.
Private Function CopulaHint(ByVal isCopula As Boolean, ByVal target As Range) As String
    If Not isCopula Then Exit Function
    CopulaHint = vbCrLf & vbCrLf & "Feed one column into each distribution's Trials argument:" & vbCrLf & _
                 "   =" & modMonteCarlo.McFunctionName("fx.RiskNormal") & "(100, 15, CHOOSECOLS(" & _
                 target.Cells(1, 1).Address(False, False) & "#, 1))"
End Function


' --- guards and plumbing -----------------------------------------------------

Private Function HaveWorkbook(ByRef wb As Workbook) As Boolean
    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        Warn "Open a workbook first."
        Exit Function
    End If
    HaveWorkbook = True
End Function

' InputBox, not Application.InputBox: StrPtr distinguishes Cancel from an
' answer the user deliberately left empty.
Private Function AskText(ByVal prompt As String, ByVal defaultText As String) As String
    Dim answer As String
    answer = InputBox(prompt, DIALOG_TITLE, defaultText)
    If StrPtr(answer) = 0 Then Exit Function
    AskText = Trim$(answer)
End Function

' What the install step did, for the closing message - or "" if nothing.
Private Function InstallNote(ByVal added As Long, ByVal fromVer As String) As String
    If Len(fromVer) > 0 Then
        InstallNote = "This workbook's Monte Carlo functions were updated from " & fromVer & _
                      " to " & modMonteCarlo.MC_LIBRARY_VERSION & ". Check any statistics blocks: " & _
                      "their layout can change between versions."
    ElseIf added > 0 Then
        InstallNote = added & " Monte Carlo function" & IIf(added = 1, " was", "s were") & _
                      " added to this workbook, so it keeps working for people who do not have XL Edge."
    End If
End Function

Private Sub Warn(ByVal msg As String)
    MsgBox msg, vbExclamation, DIALOG_TITLE
End Sub

Private Sub ShowError()
    Dim n As Long, t As String
    n = Err.Number
    t = Err.description
    AppStateManager.FastModeOff
    modXLEdgeHelpers.ReportError n, t, DIALOG_TITLE
End Sub

Private Function NameList(ByVal names As Collection) As String
    Dim s As String, v As Variant
    For Each v In names
        s = s & vbCrLf & "   " & CStr(v)
    Next v
    NameList = s
End Function
