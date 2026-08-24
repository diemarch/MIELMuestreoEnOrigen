Sub LoteBorrar(UValue)
	if msgbox( "¿Está seguro de borrar el lote seleccionado?", 4+32, document.title  ) = 6 then
		form1.hdnUValueToDelet.Value = UValue
		form1.submit()
	end if
End sub