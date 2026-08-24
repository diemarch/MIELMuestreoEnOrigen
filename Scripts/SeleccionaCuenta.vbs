Sub SeleccionaCuenta( Nombre, objCuenta, objNombre )
	Dim cUrl
	Dim cPar
		
	cUrl = "CuentasSeleccionar.aspx?Nombre=" & Trim( Nombre )
	cPar = "Center:Yes;dialogHeight:500px;dialogWidth:600px;help:no;resizable:no;status:no"
	cPar = window.showModalDialog( cUrl, "" , cStr( cPar ) )
	If Len( cPar ) <> 0 Then
		Dim aRes 
		aRes = Split( cPar, "|" )
		objCuenta.Value = aRes( 0 )
		objNombre.Value = aRes( 1 )
	End If
End Sub	
