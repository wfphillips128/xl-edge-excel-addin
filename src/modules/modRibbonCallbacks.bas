Attribute VB_Name = "modRibbonCallbacks"
Option Explicit

' ============================================================================
'  modRibbonCallbacks
'  Ribbon entry points for the 2.42 features. Deliberately an ordinary module
'  (no Option Private Module), so the ribbon is sure to find them, while the
'  modules doing the work ARE private: their Public functions cannot be called
'  from a worksheet cell. These are Subs taking the ribbon's control argument,
'  which a cell formula cannot call either. Each one only hands over.
' ============================================================================

Public Sub CheckForUpdatesNow(control As IRibbonControl)
    modUpdate.UI_CheckForUpdates
End Sub

Public Sub ShowWhatsNewNow(control As IRibbonControl)
    modWhatsNew.UI_ShowWhatsNew
End Sub

Public Sub ExportMySettings(control As IRibbonControl)
    modSettingsTransfer.UI_ExportMySettings
End Sub

Public Sub ImportMySettings(control As IRibbonControl)
    modSettingsTransfer.UI_ImportMySettings
End Sub

Public Sub CopySupportInfo(control As IRibbonControl)
    modSupport.UI_CopySupportInfo
End Sub

Public Sub UninstallXLEdge(control As IRibbonControl)
    modSupport.UI_UninstallXLEdge
End Sub

Public Sub ShowFormulaProblems(control As IRibbonControl)
    modProblems.UI_ShowFormulaProblems
End Sub

Public Sub ShowWorkbookAnalysis(control As IRibbonControl)
    modWorkbookAnalysis.UI_ShowWorkbookAnalysis
End Sub

Public Sub ShowModelMap(control As IRibbonControl)
    modModelMap.UI_ShowModelMap
End Sub

Public Sub ShowReconcile(control As IRibbonControl)
    modReconcile.UI_ReconcileLists
End Sub

Public Sub ShowCopyStyles(control As IRibbonControl)
    modCopyStyles.UI_CopyStyles
End Sub

Public Sub ShowLambdaSolver(control As IRibbonControl)
    modSolverUI.UI_ShowLambdaSolver
End Sub
