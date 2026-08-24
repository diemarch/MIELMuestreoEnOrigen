<%'En este archivo realiza la autorización del usuario y deben quedar
  'generadas las variables de session VePuerto, Gcuenta, SupervisorPuerto y Supervisor
set oConect = server.createobject("ADODB.connection")
set oRecord = server.createobject("ADODB.recordset")

session("PuertaElegida") = Request("xPuerta")

'response.write "PUERTA: "
'response.write session("PuertaElegida")

xGateway = Request("xGateway")

'response.write "GATEWAY: "
'response.write Request("xGateway")

oConect.open Application("DSN"), Application("user"), Application("passw")

'si en valores de la puerta de acceso a cada puerto hay un 1 el usuario
'que es cliente ve la consulta como si fuera un exportador
Session("VeMas") = ""

dim cArrayCuentas
dim cSQL
cSQL = "SELECT d_no, valores as valores FROM a_access" & _
       " WHERE trim(upper(u_no))= '" & ucase(trim(session("gusuario"))) & "'"

Select Case Request("xPuerta")
Case "1" 'Puerto Quequen
        cSQL = cSQL & " AND TRIM(d_no) IN ('1','120','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "1" 
	               		session("vepuerto")="Y"
	               		session("VeMas") = oRecord("valores")
	               	case  "120" ' filtra cuenta hija
	             		 session("gcuentahija") = orecord("valores")
	        		case  "121" ' filtra cuenta madre o 0 si es supervisor
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Provider=MSDAORA.1;Data Source=ACA_NECO"
		Session("user")= "puerto_neco"
		Session("passw") ="bitss79"
		Session("NombrePuertoElegido") = "Quequen"

Case "11" 'Puerto San Lorenzo
        cSQL = cSQL & " AND TRIM(d_no) IN ('11','120','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "11" 
	               		session("vepuerto")="Y"
	               		session("VeMas") = oRecord("valores")
	               	case  "120" ' filtra cuenta hija
	             		 session("gcuentahija") = orecord("valores")
	        		case  "121" ' filtra cuenta madre o 0 si es supervisor
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Provider=MSDAORA.1;Data Source=ACALORE"
		Session("user")= "puerto_slorenzo"
		Session("passw") ="bitss79"
		Session("NombrePuertoElegido") = "San Lorenzo"

Case "12" 'Puerto de Rio Tercero
        cSQL = cSQL &  " AND TRIM(d_no) IN ('12','121','500','502','504','900') ORDER BY d_no"
		oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "12" 
	               		session("vepuerto")="Y"
	               		session("VeMas") = oRecord("valores")
	        		case  "121" 
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If	
		Session("DSN") = "Data Source=aca_rosario; User Id=puerto_rtercero; Pwd=bitss79"
		Session("NombrePuertoElegido") = "Río Tercero"
Case "16" 'Puerto Vilelas
        cSQL = cSQL & " AND TRIM(d_no) IN ('16','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "16" 
	               		session("vepuerto")="Y"
	               		session("VeMas") = oRecord("valores")
	        		case  "121" ' usa la misma puerta para filtrar que rtercero
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Data Source=aca_rosario; User Id=puerto_vilelas; Pwd=bitss79"
		Session("NombrePuertoElegido") = "Vilelas"
Case "17" 'Puerto Selva
        cSQL = cSQL & " AND TRIM(d_no) IN ('17','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "17" 
               		session("vepuerto")="Y"
               		session("VeMas") = oRecord("valores")
	        		case  "121" ' usa la misma puerta para filtrar que rtercero
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Data Source=aca_rosario; User Id=puerto_selva; Pwd=bitss79"
		Session("NombrePuertoElegido") = "Selva"

Case "18" 'Puerto Barrow
        cSQL = cSQL & " AND TRIM(d_no) IN ('18','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "18" 
               		session("vepuerto")="Y"
               		session("VeMas") = oRecord("valores")
	        		case  "121" ' usa la misma puerta para filtrar que rtercero
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Data Source=aca_rosario; User Id=PUERTO_BARROW; Pwd=bitss79"
		Session("NombrePuertoElegido") = "Barrow"

Case "19" 'Puerto Tres Arroyos
        cSQL = cSQL & " AND TRIM(d_no) IN ('19','121','500','502','504','900') ORDER BY d_no"
	    oRecord.open cSQL, oConect
	    If NOT oRecord.eof Then
	        Do While NOT oRecord.Eof
	            Select Case oRecord("d_no")
	          		case  "19" 
               		session("vepuerto")="Y"
               		session("VeMas") = oRecord("valores")
	        		case  "121" ' usa la misma puerta para filtrar que rtercero
	             		 session("gcuenta") = orecord("valores")
	                Case "500"
	          		    session("SupervisorPuerto")="Y"
	                Case "502", "504"
	          		    xgateway="Y"
			        Case "900" 
	                    session("supervisor") = "Y"
	                    session("gcuenta") = "0"
	            End Select 
	            oRecord.MoveNext
	        Loop
	    End If
		Session("DSN") = "Data Source=ACAbasedsn; User Id=PUERTO_TARROYO; Pwd=bitss79"
		Session("NombrePuertoElegido") = "Tres Arroyos"

End Select
'oRecord.close
Set oRecord = Nothing
oConect.close
Set oConect = Nothing

If IsNull(Session("gcuenta")) Then
	Session("gcuenta") = ""
End If


response.write "VEMIEL    "
response.write session("VConsultaMiel")

response.end

'CONTROLA QUE TENGA ALGUNA DE LAS TRES CONDICIONES NECESARIAS PARA ENTRAR
If session("VePuerto") = "N" AND session("Supervisor")="N" AND session("SupervisorPuerto")="N" Then
    Response.Redirect "eerror.asp?msg=""Usuario no autorizado a acceder al sistema"""
End If
	
'CONTROLA QUE SI ES SUPERVISORPUERTO TAMBIEN SEA VEPUERTO
If session("SupervisorPuerto")="S" AND session("VePuerto") = "N" AND session("Supervisor")="N" Then
    Response.Redirect "eerror.asp?msg=""Usuario no autorizado a acceder al sistema"""
End If

'CONTROLA QUE SI TIENE SOLAMENTE VEPUERTO TENGA CUENTAS PARA CONSULTAR, DE LO CONTRARIO VERIA TODO Y NO ES SUPERVISOR
If (session("Supervisor")="N" AND session("SupervisorPuerto")="N" AND session("VePuerto") = "Y")  AND (session("gcuenta") = "" OR session("gcuenta") = "0") AND session("gcuentahija") = "" then
    Response.Redirect "eerror.asp?msg=""El usuario no tiene atributos para ingresar al sistema"""
End If
if TRIM(session("gcuenta")) <> "0" AND TRIM(session("gcuenta")) <> "" then
	cArrayCuentas = Split( session("gcuenta") , "|")
	session("filtrocuentas") = " ( "
	For i = LBound( cArrayCuentas ) TO UBound( cArrayCuentas )
		session("filtrocuentas") = session("filtrocuentas") & cArrayCuentas(i)
		if i <> UBound( cArrayCuentas ) then
			session("filtrocuentas") = session("filtrocuentas") & ", "
		end if
	Next
	session("filtrocuentas") = session("filtrocuentas") & " )"
Else
	if session("gcuentahija") <> "0" AND session("gcuentahija") <> "" then
		cArrayCuentas = Split( session("gcuentahija") , "|")
		session("FiltroCuentasHijas") = " ( "
		For i = LBound( cArrayCuentas ) TO UBound( cArrayCuentas )
			session("FiltroCuentasHijas") = session("FiltroCuentasHijas") & cArrayCuentas(i)
			if i <> UBound( cArrayCuentas ) then
				session("FiltroCuentasHijas") = session("FiltroCuentasHijas") & ", "
			end if
		Next
		session("FiltroCuentasHijas") = session("FiltroCuentasHijas") & " )"
	end if
end if
session("autent") = "1"

if xgateway="Y" then
	 If session("VeMas") = "1" Then 
        Response.Redirect "marco.asp?xllama=1"
	 Else 
	     Response.Redirect "marco.asp?xllama=3"
	 End If    
else
    If session("gcuenta")<>"0" then
		'VE LAS EXISTENCIAS
        Response.Redirect "marco.asp?xllama=1"
    Else 
		'VE LOS RBSCWEB
   	    Response.Redirect "marco.asp?xllama=2"
	End If 
End If%>
