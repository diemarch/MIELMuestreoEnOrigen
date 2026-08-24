<%Public Function SacaEspecial(Palabra)
'esta funcion saca los espacios y otros caracteres que no pueden estar en un texto de XML
Dim I
SacaEspecial = ""
if isnull(palabra) then
	exit function
end if
For I = 1 To Len(Palabra)
    If Mid(Palabra, I, 1) <> "<" And Mid(Palabra, I, 1) <> ">" And Mid(Palabra, I, 1) <> "&" Then
        SacaEspecial = SacaEspecial & Mid(Palabra, I, 1)
    Else
    	select case Mid(Palabra, I, 1)
    		case "<"
    			SacaEspecial = SacaEspecial & "&lt;"
    		case ">"
    			SacaEspecial = SacaEspecial & "&gt;"
    		case "&"
    			SacaEspecial = SacaEspecial & "&amp;"
    	end select 	
    End If
Next
end function%>