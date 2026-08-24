Sub window_onload       
	if trim(form1.hdnPrintInfo.value) <> "" then
		window.open( form1.hdnPrintInfo.value )
		window.close
	end if
End Sub


