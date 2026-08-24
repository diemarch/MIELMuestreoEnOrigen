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

Sub txtFecDesde_OnChange()
	Form1.txtFecDesde.Value=Trim(Form1.txtFecDesde.Value)
	Call ControlFecha(Form1.txtFecDesde.Value)
End Sub

Sub txtFecHasta_OnChange()
	Form1.txtFecHasta.Value=Trim(Form1.txtFecHasta.Value)
	call ControlFecha(Form1.txtFecHasta.Value)
End Sub

Sub lnkProSel_OnClick()
	Call SeleccionaCuenta( "", Form1.txtCtaPro, Form1.txtNomPro )
	Call Form1.txtFecDesde.Focus()
End Sub

Sub txtNomPro_OnChange()
	Call SeleccionaCuenta( Form1.txtNomPro.Value, Form1.txtCtaPro, Form1.txtNomPro )
	Call Form1.txtFecDesde.Focus()
End Sub
