Sub window_onload
	If form1.hdnImprim.value = "1" Then
		If Trim(Form1.hdnPrintInfo.Value) <> "" Then
			Call window.open( Form1.hdnPrintInfo.Value )
			Form1.hdnPrintInfo.Value = ""
		End If
	Else
		on error resume next
		dim lNoActivo
		lNoActivo = Form1.chkInePro.disabled 
		if lNoActivo then
			Form1.chkRenapa.Focus()
		else
			if Form1.chkInePro.Checked Then
				Form1.txtNomPro.Focus()
			else
				Form1.chkInePro.Focus()
			end if
		end if
	End If
End Sub

sub chkInePro_OnClick()
	if form1.chkInePro.checked Then
		Form1.txtNomPro.Disabled = false
		Form1.txtNroCui.Disabled = true
		Form1.txtNomPro.value = ""
		Form1.txtCtaPro.value = ""
		Form1.txtNomPro.ReadOnly = false
		Call Form1.txtNomPro.Focus()
	else
		Form1.txtNomPro.Disabled = true
		Form1.txtNroCui.Disabled = false
		Call Form1.txtNroCui.Focus()
	end if
end sub

Sub txtNroCui_OnChange()
	dim cVal 
	cVal = trim( form1.txtNroCui.Value )
	if cVal <> "" then
		Dim cUrl
		Dim cPar
			
		cUrl = "ProductorSeleccionar.aspx?NroCuit=" & cVal
		cPar = "Center:Yes;dialogHeight:100px;dialogWidth:250px;help:no;resizable:no;status:no"
		cPar = window.showModalDialog( cUrl, "" , cStr( cPar ) )
		If Len( cPar ) = 0 Then
			form1.txtNroCui.value = ""
			form1.txtNroCui.Focus()
		else
			Dim aRes 
			aRes = Split( cPar, "|" )
			if aRes( 2 ) = "0" then				'La cuenta no existe
				if aRes( 3 ) = "1" then			'Utiliza el valor por default
					form1.txtCtaPro.value = aRes( 0 )
					form1.chkInePro.checked = true
					form1.txtNomPro.ReadOnly = false
					form1.txtNomPro.value = ""
				else
					form1.txtNroCui.value = ""
					form1.chkInePro.checked = false
				end if
			else
				form1.chkInePro.checked = false
				form1.txtCtaPro.value = aRes( 0 )
				form1.txtNomPro.value = aRes( 1 )
				form1.chkRenapa.focus()
			end if
		End If
	end if
End Sub

Sub lnkProcedeFind_OnClick()
	Dim cPar
		
	cPar = "Center:Yes;dialogHeight:500px;dialogWidth:600px;help:no;resizable:no;status:no"
	cPar = window.showModalDialog( "ProcedenciaSeleccionar.aspx", "" , cStr( cPar ) )
	If Len( cPar ) <> 0 Then
		Dim aRes 
		aRes = Split( cPar, "|" )
		form1.txtProcedeCodigo.Value = aRes( 0 )
		form1.txtProcedeNombre.Value = aRes( 1 )
	End If
End Sub	

'Sub lnkProSel_OnClick()
'	Call SeleccionaCuenta( "", Form1.txtCtaPro, Form1.txtNomPro )
'	Call Form1.chkRenapa.Focus()
'End Sub



'Sub txtNomPro_OnChange()
'	Call SeleccionaCuenta( Form1.txtNomPro.Value, Form1.txtCtaPro, Form1.txtNomPro )
'	Call Form1.chkRenapa.Focus()
'End Sub		
