Sub TamboresImprimir(Clave, Cantidad)
	If Cantidad > 0 Then
		dim cPar
		'cPar = "Center:Yes;dialogHeight:30px;dialogWidth:225px;resizable:no;status:no;scroll:off"
		'Call window.showModalDialog( "PedidoPrint3.aspx?Origen=ConsultaPedidosBody&Clave=" & Clave, , cStr( cPar ))
		'window.open( "PedidoPrint3.aspx?Origen=ConsultaPedidosBody&Clave=" & Clave )
		window.showModalDialog( "PedidoPrint3.aspx?Clave=" & Clave )
	End If
End Sub