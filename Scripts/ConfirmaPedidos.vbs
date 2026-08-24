Sub ControlFecha( strFecha )				
	if strFecha = "" then
		Form1.cmdBuscar.disabled = False
	Else
		if IsDate(strFecha) then
			Form1.cmdBuscar.disabled = False
		Else
			Form1.cmdBuscar.disabled = True
		end if
	end if	
End Sub

Sub txtDesFec_OnChange()
	Form1.txtDesFec.Value=Trim(Form1.txtDesFec.Value)
	Call ControlFecha(Form1.txtDesFec.Value)
End Sub

Sub txtHasFec_OnChange()
	Form1.txtHasFec.Value=Trim(Form1.txtHasFec.Value)
	call ControlFecha(Form1.txtHasFec.Value)
End Sub

Sub ChangeSelection( state )
	Dim t
	Dim f
	
	on error resume next

	Set t = window.ifmDatos.document.all.item( "tblDatos" )
	Set f = window.ifmDatos.document.all.item("Form1")
	
	if t <> nothing then 
		If t.Rows.Length > 1 Then
			For i = 0 To t.Rows.Length - 1					
				f.chkSelect( i ).Checked = state
			Next
		elseif t.Rows.Length = 1 then
			f.chkSelect.Checked = not FormBody.chkSelect.Checked
		End if
	end if
End Sub

sub WriteSelection()
	Dim t
	Dim f
	dim k 
	
	on error resume next

	Set t = window.ifmDatos.document.all.item( "tblDatos" )
	Set f = window.ifmDatos.document.all.item("Form1")
	
	if t <> nothing then 
		If t.Rows.Length > 1 Then
			For i = 0 To t.Rows.Length - 1					
				if f.chkSelect( i ).Checked Then
					if len( k ) > 0 then k = k & "|" 
					k = k & f.chkSelect( i ).Id
				end if
			Next
		elseif t.Rows.Length = 1 then
			if f.chkSelect.Checked then
				k = f.chkSelect.ID
			end if
		End if
	end if
	
	if len( k ) = 0 then
		call msgbox( "Debe seleccionar algún lote para confirmar" )
	else
		if msgbox( "Esta seguro de confirmar el(los) lote(s) seleccionado(s)", 4+32, document.title  ) = 6 then
			form1.hdnClaves.Value = k
			form1.submit()
		end if
	end if
end sub
