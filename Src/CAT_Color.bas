Attribute VB_Name = "CAT_Color"
'{GP:7}
'{Ep:swbcgColor}
'{Caption:±³¾°ÑÕÉ«}
'{ControlTipText:Ò»¼üÇÐ»»°×µ×½ØÍ¼Ä£Ê½ÓëÄ¬ÈÏ¹¤×÷±³¾°}
'{BackColor:}

Option Explicit

Private Const mdlname As String = "CAT_Color"

Sub swbcgColor()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then GoTo Cleanup
    On Error GoTo ErrHandler

    Dim oWindow As Object: Set oWindow = CATIA.ActiveWindow
    Dim oViewer As Object: Set oViewer = oWindow.ActiveViewer

    Dim curColor(2) As Variant
    oViewer.GetBackgroundColor curColor

    Dim btnCaption As String
    ' ÅÐ¶Ïµ±Ç°ÊÇ·ñÎª´¿°×±³¾° (1, 1, 1)
    If curColor(0) = 1 And curColor(1) = 1 And curColor(2) = 1 Then
        ' »Ö¸´Ä¬ÈÏÉîÀ¶»Ò±³¾° + ÏÔÊ¾½á¹¹Ê÷
        oViewer.PutBackgroundColor Array(0.2, 0.2, 0.4)
        oWindow.Layout = catWindowSpecsAndGeom
        btnCaption = "±³¾°(Ä¬ÈÏ)"
    Else
        ' ÇÐ»»´¿°×½ØÍ¼±³¾° + Òþ²Ø½á¹¹Ê÷
        oViewer.PutBackgroundColor Array(1, 1, 1)
        oWindow.Layout = catWindowGeomOnly
        btnCaption = "±³¾°(´¿°×)"
    End If

    oViewer.Update

    If Not g_Btn Is Nothing Then
        g_Btn.Caption = btnCaption
    End If

Cleanup:
    Set g_Btn = Nothing
    Exit Sub

ErrHandler:
    MsgBox "ÇÐ»»±³¾°ÑÕÉ«Ê§°Ü£º" & Err.Description, vbExclamation, "ÌáÊ¾"
    Resume Cleanup
End Sub

