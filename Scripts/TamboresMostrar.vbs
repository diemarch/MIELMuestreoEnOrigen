Sub TamboresMostrar(Clave, Lote)
	Dim cUrl
	Dim cPar
		
	cUrl = "DatosTambores.aspx?Clave=" & Trim( Clave ) & "&Lote=" & Trim( Lote )
	cPar = "Center:Yes;dialogHeight:225px;dialogWidth:745px;help:no;resizable:no;status:no"
	cPar = window.showModalDialog( cUrl, "" , cStr( cPar ) )
End sub