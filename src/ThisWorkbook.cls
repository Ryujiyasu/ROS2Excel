Option Explicit

Private Sub Workbook_Open()
    RtpsApp.ForgetHandles
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    RtpsApp.StopListen
End Sub
