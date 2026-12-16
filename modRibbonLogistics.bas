Attribute VB_Name = "modRibbonLogistics"
Option Explicit

' Ergaenzende Ribbon-Aufrufe. Das vorhandene modRibbon bleibt bestehen.
Public Sub Ribbon_LogisticsSplit(control As IRibbonControl)
    modLogisticsSplitting.Logistik_Verpackungen_Aufteilen
End Sub

Public Sub Ribbon_LogisticsMerge(control As IRibbonControl)
    modLogisticsSplitting.Logistik_Verpackungen_Zurueckschreiben
End Sub
