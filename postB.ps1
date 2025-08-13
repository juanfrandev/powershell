#
# post.ps1
# v3.1
#
# versión PowerShell: 2.0
#
# Script que trata los ficheros recibidos por EDITran.
#
# [jop89s, 03/09/2015]
#
# v2.0 - Envío por FTP y SMB.
# v2.1 - Excepción de renombrar en sesión 8970CORARR.
# v3.1 - Múltiples destinos FTP, pero solo un destino SMB en una misma transmisión.


#**************************************
# Variables                           #
#**************************************
$mdebug = 0
# mdebug = 1 => Para pruebas.
#               Genera salida en línea de comandos y no crea fichero de log.
#               No envía correo.
# mdegug = 0 => Producción. 
#               No genera salida en línea de comandos.
#               Envía correo.
$ahora = Get-Date
$sufijo = Get-Date -format _ddMMyyyy_HHmmss
$directorio = @()
$nomsesion = $args
$banco = $args[0].subString(0,4)
$aplicacion = $args[0].trim($banco)
$sesion = 0
$bandejarecepcion = ""
$extension = 0
$cmdnl = ""
$enviafiles = ""
$protocolo = ""
$listservdestino = New-Object System.Collections.Generic.List[System.String]
$servdestino = ""
$listuserdestino = New-Object System.Collections.Generic.List[System.String]
$userdestino = ""
$listcarpdestino = New-Object System.Collections.Generic.List[System.String]
$carpdestino = ""
$envcorreo = ""
$dircorreo = ""
$listdircorreo = New-Object System.Collections.Generic.List[System.Object]
$ficherolog = ""
$errornl = 0
$conn= New-Object System.Data.SqlClient.SqlConnection
$conn.ConnectionString = "Data Source=EDITRAN-PRO-SA1\SQLEXPRESS;DataBase=DB_DGI_ADME;User Id=dgi;Password=dgi;"
$smtpfrom = "editran@carm.es"
$smtpserver = "relay.carm.es"


#-------------------------------------------------------------#
# Recaba los datos de la sesión EDItran.                      #
#                                                             #
#-------------------------------------------------------------#
Function DatosSesionEDI
{
	#
	# Determino id de sesión en la base de datos.
	# Este dato será útil para posteriores consultas.
	$conn.open()	
	$querysesion="SELECT idSesion FROM Sesiones WHERE NumSesion='$aplicacion' AND IdBanco in (SELECT IdBanco FROM Bancos WHERE AN4='$banco')"
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $querysesion
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$sesion=$resultado.GetValue($1)
	}
	$conn.close()
	
	return $sesion
}

#-------------------------------------------------------------#
# Extrae la ruta de la bandeja de recepción.                  #
#                                                             #
#-------------------------------------------------------------#
Function ConsultaBandejaRec {
	#
	# Consulto la ruta de la bandeja de recepción.
	$querybandeja="SELECT DirectorioOrigen FROM Sesiones WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $querybandeja
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$bandejarecepcion=$resultado.GetValue($1)
	}
	$conn.close()
	
	return $bandejarecepcion
}

#-------------------------------------------------------------#
# Extrae el último número de extensión para renombrar los     #
# ficheros recibidos.                                         #
#                                                             #
#-------------------------------------------------------------#
Function ConsultaExtension {
	#
	# Último número usado para renombrar los ficheros en esta sesión.
	$ultimonumero="SELECT UltimoNumero FROM Sesiones WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $ultimonumero
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$extension=$resultado.GetValue($1)
	}
	$conn.close()
	
	return $extension
}

#-------------------------------------------------------------#
# Determina el comando NL a aplicar.                          #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaCmdNL {	
	#
	# Consulto el comando NL a aplicar.
	$querycmdnl="SELECT ComandoDosNL FROM Sesiones WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $querycmdnl
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$cmdnl=$resultado.GetValue($1)
	}
	$conn.close()
		
	return $cmdnl
}

#-------------------------------------------------------------#
# Determina si hay que enviar a un servidor remoto.           #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaEnvio {
	#
	# Consulto si hay que enviar ficheros a un servidor remoto.
	$queryftp="SELECT EnviarPorFTP FROM Sesiones WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $queryftp
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$enviafiles=$resultado.GetValue($1)
	}
	$conn.close()

	return $enviafiles
}

#-------------------------------------------------------------#
# Determina si los ficheros se transfieren por FTP ó por SMB. #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaProtDestino {
	#
	# Consulto si hay que enviar ficheros a un servidor remoto.
	$queryprotocolo="SELECT denominacion FROM FTPS WHERE idFTP IN (SELECT idFTP FROM SesionesFTPS WHERE idSesion=$sesion)"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $queryprotocolo
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$protocolotmp=$resultado.GetValue($1)
	}
	$conn.close()
	
    $protocolo = $protocolotmp.subString(0,3)
	return $protocolo
}
#-------------------------------------------------------------#
# Determina si hay que enviar por correo.                     #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaCorreo {
	#
	# Consulto si hay que enviar ficheros por correo.
	$querycorreo="SELECT EnviarCorreo FROM Sesiones WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $querycorreo
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$envcorreo=$resultado.GetValue($1)
	}
	$conn.close()
		
	return $envcorreo
}

#-------------------------------------------------------------#
# Determina el servidor destino de los ficheros.              #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaServDestino {
	# 
	# Recabo datos FTP
	$queryservdestino = "SELECT servidor FROM FTPS WHERE idFTP IN (SELECT idFTP FROM SesionesFTPS WHERE idSesion=$sesion)"

	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $queryservdestino
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
   		$listservdestino.Add($resultado.GetValue($1))
	}
	$conn.close()
	
}

#-------------------------------------------------------------#
# Determina el usuario para la conexión ftp.                  #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaUserDestino {
	$queryuserdestino = "SELECT usuario FROM FTPS WHERE idFTP IN (SELECT idFTP FROM SesionesFTPS WHERE idSesion=$sesion)"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $queryuserdestino
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$listuserdestino.Add($resultado.GetValue($1))
	}
	$conn.close()

}

#-------------------------------------------------------------#
# Determina la carpeta destino en el servidor ftp.            #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaCarpDestino {
	$querycarpdestino = "SELECT directoriodestino FROM FTPS WHERE idFTP IN (SELECT idFTP FROM SesionesFTPS WHERE idSesion=$sesion)"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $querycarpdestino
	$resultado = $command.ExecuteReader()
	while ($resultado.Read())
	{
		$listcarpdestino.Add($resultado.GetValue($1))
	}
	$conn.close()

}

#-------------------------------------------------------------#
# Determina direcciones de correo interno (bInterno)          #
# a las que enviar notificación por correo.                   #
#                                                             #
#-------------------------------------------------------------#	
Function ConsultaDirCorreo {
	# 
	# Recabo datos Correo
	$queryemail = "SELECT email FROM Contactos WHERE idContacto IN (SELECT idContacto FROM SesionesContactos WHERE idSesion=$sesion and bInterno=1)"

    $conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $queryemail
	$resultado = $command.ExecuteReader()
    $contador = $resultado.FieldCount
    while ($resultado.Read())
	{
        $listdircorreo.Add($resultado.GetValue($1))
	}
	$conn.close()
}

#-------------------------------------------------------------#
# Renombra el fichero o ficheros recibidos según:             #
#       sesion_fecha_hora.n                                   #
#                                                             #
#     - n es un número secuencial.                            #
#                                                             #
#-------------------------------------------------------------#	
Function RenombraFicheros {	
	#
	# Renombra los ficheros de la bandeja de recepción.
	# El formato es: nomsesion_fecha_hora.extensionnumerica
    if ($mdebug -eq 1) {
	    Write-Host "."
	    Write-Host "| Renombro ficheros en bandeja de recepcion."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output ".Renombro ficheros." | Out-File -Append $ficherolog
    }
	$i=$extension
	foreach ($fichero in $directorio)
	{
        if ($mdebug -eq 1) {
		    Write-Host "| Fichero original              : " -NoNewLine
		    Write-Host $fichero -foreground yellow
        } else {
            Write-Output "| Fichero original     > $fichero" | Out-File -Append $ficherolog
        }
		Rename-Item $bandejarecepcion\$fichero $banco$aplicacion$sufijo.$i
        if ($mdebug -eq 1) {
		    Write-Host "||| Fichero renombrado          : " -NoNewLine
		    Write-Host $banco$aplicacion$sufijo.$i -foreground red
        } else {
            Write-Output "|-- Fichero renombrado > $banco$aplicacion$sufijo.$i" | Out-File -Append $ficherolog
        }
		$i=$i+1
	}
    if ($mdebug -eq 1) {
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }

	#
	# Actualizo base de datos con último número de fichero.
	$actualiza="UPDATE Sesiones SET UltimoNumero=$i WHERE idSesion=$sesion"
	$conn.open()
	$command = New-Object System.Data.SQLClient.SQLCommand
	$command.Connection = $conn
	$command.CommandText = $actualiza
	$rowsAffected = $command.ExecuteNonQuery()
	#Write-Host ".--Filas actualizadas: "$rowsAffected
	$conn.close()
}

#---DE MOMENTO ESTA FUNCION NO SE USA-------------------------#
# Quita la extensión .old de los ficheros copia de los        #
# originales tras la aplicación con éxito de NL.              #
#                                                             #
#-------------------------------------------------------------#	
#Function QuitaExtensionOld {	
#    #
#    # La variable directorio solo contiene los ficheros renombrados 
#    # que son los que tienen el NL aplicado en este punto. Para leer los
#    # ficheros originales, que han sido renombrados a .old, hay que referescar
#    # la variable.
#    #
#	$directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}
#
#	Write-Host "."
#	Write-Host ".Quito la extensión old de los ficheros."
#	Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
#	foreach ($fichero in $directorio)
#	{
#		Write-Host "| Fichero original              : " -NoNewLine
#		Write-Host $fichero -foreground yellow
#       $ficherosinold=$fichero -replace "\.old"
#		Rename-Item $bandejarecepcion\$fichero $bandejarecepcion\$ficherosinold
#		Write-Host "||| Fichero renombrado          : " -NoNewLine
#		Write-Host $ficherosinold -foreground red
#	}
#	Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
#}

#-------------------------------------------------------------#
# Aplica el comando NL definido para esta sesión.             #
#                                                             #
#-------------------------------------------------------------#	
Function AplicaNL
{
	#
	# Aplico comando NL
	
	# Quito el * final del comando NL tal y como está en la bd y añado una \
	$cmdnl=$cmdnl -replace ".{1}$"
	$cmdnl=$cmdnl + $bandejarecepcion + "\"

    if ($mdebug -eq 1) {
	    Write-Host "."
	    Write-Host ".Aplico comando NL."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Aplico NL." | Out-File -Append $ficherolog
    }

	foreach ($fichero in $directorio)
	{
		
		$fichmodificar=$cmdnl+$fichero+" 2>&1"
        if ($mdebug -eq 1) {
		    Write-Host "|---> "$fichmodificar
        } else {
            Write-Output "|-> $fichmodificar" | Out-File -Append $ficherolog
        }

		$salidanl=Invoke-Expression $fichmodificar
        if ($salidanl) {
            if ($mdebug -eq 1) {
                Write-Host "|---> ERROR en ejecución NL." -foreground Red
            } else {
                Write-Output "|---> ERROR en ejecución NL. <---|" | Out-File -Append $ficherolog
            }
            $errornl=1
        } else {
            if ($mdebug -eq 1) {
                Write-Host "|---> Ejecución NL correcta." -foreground Green
            } else {
                Write-Output "|---> Ejecución NL correcta. <---|" | Out-File -Append $ficherolog
            }
            $errornl=0
        }
        
		
	}

    if ($mdebug -eq 1) {
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }

    return $errornl
}	

#-------------------------------------------------------------#
# Envía por ftp el fichero ó ficheros recibidos.              #
#                                                             #
#-------------------------------------------------------------#	
Function EnvioFTP
{
	#
	# Envío de ficheros por FTP.
    if ($mdebug -eq 1) {
	    Write-Host "."
	    Write-Host ".Envío de ficheros por FTP."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Envío de ficheros por FTP." | Out-File -Append $ficherolog
    }

    $i=0
    foreach ($servdestino in $listservdestino) {
        #
        # Si hay múltiples servidores FTP, obtengo usuario y carpeta de cada uno.
        $userdestino=$listuserdestino.GetRange($i,1)
        $carpdestino=$listcarpdestino.GetRange($i,1)
        #
        # Con el método que uso para enviar por ftp necesito formar la cadena
        # con formato ftp://servidor/destino/
        $urlftp='ftp://'+$servdestino+$carpdestino+'/'

        if ($mdebug -eq 1) {
            Write-Host "."
            Write-Host ".Destino ftp ==> " -NoNewline
            Write-Host $urlftp -ForegroundColor Green    
        } else {
            Write-Output "|-Destino ftp ==> $servdestino" | Out-File -Append $ficherolog
        }
    
	    if ($userdestino -eq "editran")
        {
            $palabrapaso="balofuti"
        }
        if ($userdestino -eq "sigepalftp") {
            $palabrapaso="sgpl2011"
        }

        #
        # Creo el objeto FTP
        $webclient = New-Object System.Net.WebClient
        $webclient.Credentials = New-Object System.Net.NetworkCredential($userdestino,$palabrapaso)
        	
        #
        # Leo los ficheros que deben ser enviados en la bandeja de recepción.	
	    $directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}

	    foreach ($fichero in $directorio)
	    {
            $filename = $fichero | Select -expand Name
            if ($mdebug -eq 1) {
                Write-Host "."
		        Write-Host ".Enviando fichero - "$filename
                Write-Host "."
            } else {
                Write-Output "|-Enviando fichero > "$filename | Out-File -Append $ficherolog
            }

            try {
                if ($mdebug -eq 1) {
                    Write-Host "."
		            Write-Host ".Fichero enviado." -ForegroundColor Green
                    Write-Host "."
                } else {
                    $rutaorigen = $bandejarecepcion+"\"+$filename
                    $rutadestino = $urlftp+$fichero
                    #Write-output "- fichero              : $fichero"
                    #Write-Output "- ruta orgigen         : $bandejarecepcion\$filename"
                    #Write-Output "- uri con fichero      : $urlftp$filename"
                    #Write-Output "- ruta origen          : $rutaorigen"
                    $uri = New-Object System.Uri($rutadestino)
                    $webclient.UploadFile($uri,$rutaorigen)

                    Write-Output "|==> Fichero enviado." | Out-File -Append $ficherolog
                }
            } catch [Exception] {
                if ($mdebug -eq 1) {
                    Write-Host "."
                    Write-Host ".ERROR en FTP." -ForegroundColor Red
                    Write-Host "."
                } else {
                    Write-Output "." | Out-File -Append $ficherolog
                    Write-Output "|==> ERROR en FTP." | Out-File -Append $ficherolog
                }
            }

	    }
        
        $i=$i+1
    }

    if ($mdebug -eq 1) {
        Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } 
}

#-------------------------------------------------------------#
# Copia el fichero/s a un destino SAMBA.                      #
#                                                             #
#-------------------------------------------------------------#	
Function EnvioSMB
{
	#
	# Envío de ficheros por Samba.
    if ($mdebug -eq 1) {
	    Write-Host "."
	    Write-Host ".Envío de ficheros por Samba."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Envío de ficheros por Samba." | Out-File -Append $ficherolog
    }

    #
    # Leo los ficheros que deben ser enviados en la bandeja de recepción.	
	$directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}

    #
    # De momento, solo hay un posible destino SMB, de modo que solo 
    # tengo en cuenta el primero que aparezca en la lista.
    $userdestino=$listuserdestino.GetRange(0,1)
    $carpdestino=$listcarpdestino.GetRange(0,1)
    $servdestino=$listservdestino.GetRange(0,1)

	if ($userdestino -eq "CARMMSDA\editran")
    {
        $palabrapaso="`$d3T:4`$"
    }
    #
    # Mapea la unidad de red.
    $mapeounidad = "net use x: \\"+$servdestino+"\"+$carpdestino+" /user:$userdestino '$palabrapaso' 2>&1"
    if ($mdebug -eq 1) {
        Write-Host "."
        Write-Host ".Destino samba ==> " -NoNewline
        Write-Host $mapeounidad -ForegroundColor Green         
    } else {
        Write-Output "| Destino samba." | Out-File -Append $ficherolog
        Write-Output "|- \\$servdestino\$carpdestino" | Out-File -Append $ficherolog
    }
    $salidacmd = Invoke-Expression $mapeounidad
    $errornet = ($salidacmd | out-string).length
    
    switch ($errornet) {
        46 {
            if ($mdebug -eq 1) {
                Write-Host "|==> Unidad mapeada." -ForegroundColor Green
                foreach ($fichero in $directorio) {
                    Write-Host "|-Copy-Item -Path $bandejarecepcion\$fichero x:" -ForegroundColor Yellow
                }
            } else {
                Write-Output "|==> Unidad mapeada." | Out-File -Append $ficherolog
                #
                # Copia el fichero/s en la unidad mapeada.
                foreach ($fichero in $directorio) {
                    Copy-Item -Path $bandejarecepcion\$fichero x:
                    Write-Output "|-- Fichero copiado > $fichero" | Out-File -Append $ficherolog
                }
            }

            #
            # Desmapea la unidad de red.
            $desmapeaunidad = "net use x: /delete /yes 2>&1"
            $salidacmd = Invoke-Expression $desmapeaunidad
            if ($mdebug -eq 1) {
                Write-Host "|==> Unidad desmapeada." -ForegroundColor Green
            } else {
                Write-Output "|==> Unidad desmapeada." | Out-File -Append $ficherolog
            }

            break
        }
        418 {
            if ($mdebug -eq 1) {
                Write-Host "|==> ERROR: contraseña incorrecta." -ForegroundColor Red
            } else {
                Write-Output "|==> ERROR: contraseña incorrecta." | Out-File -Append $ficherolog
            }
            break
        }
        425 {
            if ($mdebug -eq 1) {
                Write-Host "|==> ERROR: unidad ya mapeada." -ForegroundColor Red
            } else {
                Write-Output "|==> ERROR: unidad ya mapeada." | Out-File -Append $ficherolog
            }
        }
        default {
            if ($mdebug -eq 1) {
                Write-Host "|==> ERROR desconocido." -ForegroundColor Red
            } else {
                Write-Output "|==> ERROR desconocido." | Out-File -Append $ficherolog
            }
            break
        }

    }

    if ($mdebug -eq 1) {
        Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } 
}

#-------------------------------------------------------------#
# Envía por ftp el fichero ó ficheros recibidos.              #
#                                                             #
#-------------------------------------------------------------#	
Function ProtocoloDesconocido
{
    if ($mdebug -eq 1) {
        Write-Host "."
        Write-Host ".Protocolo de traspaso de ficheros desconocido."
        Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output ".Protocolo de traspaso de ficheros desconocido."$fichero | Out-File -Append $ficherolog        
    }
}

#-------------------------------------------------------------#
# Muestra en consola los datos relativos a la sesión.         #
#                                                             #
#-------------------------------------------------------------#	
Function SalidaConsolaDatosSesion 
{
    if ($mdebug -eq 1) {
	    Write-Host "............................."
	    Write-Host "............................."
	    Write-Host ". Ejecucion de EDIpost      ."
	    Write-Host ". Script creado por jop89s  ."
        Write-Host ". [16/02/2016]              ."
	    Write-Host "............................."
	    Write-Host "............................."
        Write-Host "."
        Write-Host ".Ejecución en modo debug."
    	Write-Host "."
    	Write-Host "."
	    Write-Host ".Datos de la sesion."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    	Write-Host "| Nombre de la Sesion             : " -NoNewLine
	    Write-Host $nomsesion -foreground red
	    Write-Host "| Entidad remota                  : " -NoNewLine
	    Write-Host $banco -foreground green
	    Write-Host "| Aplicacion                      : " -NoNewLine
	    Write-Host $aplicacion -foreground green
	    Write-Host "| Bandeja de recepcion            : " -NoNewLine
	    Write-Host $bandejarecepcion -foreground green
	    Write-Host "| Siguiente numero de extension   : " -NoNewLine
	    Write-Host $extension -foreground green
	    Write-Host "| Comando NL                      : " -NoNewLine
	    Write-Host $cmdnl -foreground green
	    Write-Host "| Transferencia a servidor remoto : " -NoNewLine
	    Write-Host $enviafiles -foreground green
	    Write-Host "|      - Protocolo                : " -NoNewLine
	    Write-Host $destino -foreground green
        if ($listservdestino.count -gt 1) {
            $i=0
            foreach ($servdestino in $listservdestino) {
	            Write-Host "|      - Servidor Destino $i       : " -NoNewLine
	            Write-Host $servdestino -foreground green
	            Write-Host "|         + Usuario               : " -NoNewLine
                $userdestino = $listuserdestino.GetRange($i,1)
	            Write-Host $userdestino -foreground green
	            Write-Host "|         + Carpeta               : " -NoNewLine
                $carpdestino = $listcarpdestino.GetRange($i,1)
	            Write-Host $carpdestino -foreground green
                $i=$i+1
            }
        } else {
            Write-Host "|      - Servidor Destino         : " -NoNewLine
            $servdestino = $listservdestino.GetRange(0,1)
	        Write-Host $servdestino -foreground green
	        Write-Host "|      - Usuario                  : " -NoNewLine
            $userdestino = $listuserdestino.GetRange(0,1)
	        Write-Host $userdestino -foreground green
	        Write-Host "|      - Carpeta                  : " -NoNewLine
            $carpdestino = $listcarpdestino.GetRange(0,1)
	        Write-Host $carpdestino -foreground green
        }
	    Write-Host "| Envio por correo                : " -NoNewLine
	    Write-Host $envcorreo -foreground green
        Write-Host "|      - Direccion                : " -NoNewLine
	    Write-Host $listdircorreo -foreground green
        Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
	    Write-Host " "
    } else {
	    Write-Output "............................."                           | Out-File $ficherolog
	    Write-Output ". Ejecucion de EDIpost      ."                           | Out-File -Append $ficherolog
	    Write-Output ".---------------------------."                           | Out-File -Append $ficherolog
	    Write-Output ".$ahora"                                                 | Out-File -Append $ficherolog
	    Write-Output "............................."                           | Out-File -Append $ficherolog
    	Write-Output "."                                                       | Out-File -Append $ficherolog
	    Write-Output ".Datos de la sesion."                                    | Out-File -Append $ficherolog
	    Write-Output "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|"                    | Out-File -Append $ficherolog
    	Write-Output "| Nombre de la Sesion              : $nomsesion"         | Out-File -Append $ficherolog
	    Write-Output "| Entidad remota                   : $banco"             | Out-File -Append $ficherolog
	    Write-Output "| Aplicacion                       : $aplicacion"        | Out-File -Append $ficherolog
	    Write-Output "| Bandeja de recepcion             : $bandejarecepcion"  | Out-File -Append $ficherolog
	    Write-Output "| Siguiente numero de extension    : $extension"         | Out-File -Append $ficherolog
	    Write-Output "| Comando NL                       : $cmdnl"             | Out-File -Append $ficherolog
	    Write-Output "| Transferencia a servidor remoto  : $enviafiles"        | Out-File -Append $ficherolog
	    Write-Output "|      - Protocolo                 : $destino"           | Out-File -Append $ficherolog
        if ($listservdestino.count -gt 1) {
            $i=0
            foreach ($servdestino in $listservdestino) {
	            Write-Output "|      - Servidor Destino $i        : $servdestino" | Out-File -Append $ficherolog
                $userdestino = $listuserdestino.GetRange($i,1)
   	            Write-Output "|         + Usuario                : $userdestino"  | Out-File -Append $ficherolog
                $carpdestino = $listcarpdestino.GetRange($i,1)
  	            Write-Output "|         + Carpeta                : $carpdestino"  | Out-File -Append $ficherolog
                $i=$i+1
            }
        } else {
            $servdestino = $listservdestino.GetRange(0,1)
            Write-Output "|      - Servidor Destino          : $servdestino"      | Out-File -Append $ficherolog
	        $userdestino = $listuserdestino.GetRange(0,1)
            Write-Output "|      - Usuario                   : $userdestino"      | Out-File -Append $ficherolog
            $carpdestino = $listcarpdestino.GetRange(0,1)
  	        Write-Output "|      - Carpeta                   : $carpdestino"      | Out-File -Append $ficherolog
        }

	    Write-Output "| Envio por correo                 : $envcorreo"         | Out-File -Append $ficherolog
        Write-Output "|      - Direccion                 : $listdircorreo"     | Out-file -Append $ficherolog
        Write-Output "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|"                    | Out-File -Append $ficherolog
    }
}

#-------------------------------------------------------------#
# Mueve el fichero ó ficheros recibidos a la carpeta          #
# originales.                                                 #
#                                                             #
#-------------------------------------------------------------#	
Function CopiaFicheroOriginales
{
    if ($mdebug -eq 1) {
    	Write-Host "."
    	Write-Host ".Copia ficheros a la carpeta Originales."
    	Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Copio ficheros en carpeta Originales." | Out-File -Append $ficherolog
    }

	foreach ($fichero in $directorio)
	{
        if ($mdebug -eq 1) {
		    Write-Host $bandejarecepcion\$fichero $bandejarecepcion\Originales\$fichero
        } else {
            Write-Output "|- $bandejarecepcion\$fichero ==> $bandejarecepcion\Originales\$fichero" | Out-File -Append $ficherolog
        }
		Copy-Item $bandejarecepcion\$fichero $bandejarecepcion\Originales\$fichero
	}

    if ($mdebug -eq 1) {
   	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }
}

#-------------------------------------------------------------#
# Mueve el fichero ó ficheros recibidos a la carpeta          #
# procesados.                                                 #
#                                                             #
#-------------------------------------------------------------#	
Function CopiaFicheroProcesados
{
    #
    # Refresco la variable directorio para que contenga los ficheros que 
    # se van a mover.
    #
	$directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}

    #
	# Copia fichero/s a la carpeta Procesados.
    if ($mdebug -eq 1) {
    	Write-Host "."
	    Write-Host ".Copia ficheros a la carpeta Procesados."
    	Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Copio ficheros en carpeta Procesados." | Out-File -Append $ficherolog
    }

	foreach ($fichero in $directorio)
	{
        if ($mdebug -eq 1) {
		    Write-Host $bandejarecepcion\$fichero $bandejarecepcion\Procesados\$fichero
        } else {
            Write-Output "|- $bandejarecepcion\$fichero ==> $bandejarecepcion\Procesados\$fichero" | Out-File -Append $ficherolog
        }
		Copy-Item $bandejarecepcion\$fichero $bandejarecepcion\Procesados\$fichero
	}
    if ($mdebug -eq 1) {
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }

}

#-------------------------------------------------------------#
# Elima ficheros .old de la bandeja de recepción.             #
#                                                             #
#-------------------------------------------------------------#	
Function EliminaFicherosOld
{
	if ($mdebug -eq 1) {
        Write-Host "."
	    Write-Host ".Ficheros .old a eliminar."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Elimino ficheros .old." | Out-File -Append $ficherolog
    }
	foreach ($fichero in $directorio)
	{
        $ficheroborrar=$fichero
        if ($mdebug -eq 1) {
		    Write-Host $ficheroborrar".old"
        } else {
            Write-Output "|--> $ficheroborrar.old" | Out-File -Append $ficherolog
        }
		Remove-Item $bandejarecepcion\$fichero.old
	}
    if ($mdebug -eq 1) {
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }

}

#-------------------------------------------------------------#
# Elima ficheros de la bandeja de recepción.                  #
#                                                             #
#-------------------------------------------------------------#	
Function LimpiaBandejaRecepcion
{
    #
    # Refresco la variable directorio para que contenga los ficheros que 
    # se van a eliminar.
    #
	$directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}

    if ($mdebug -eq 1) {
	    Write-Host "."
	    Write-Host ".Limpia bandeja de recepción."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
        Write-Output "| Limpia bandeja de recepción." | Out-File -Append $ficherolog
    }

	foreach ($fichero in $directorio)
	{
        $ficheroborrar=$fichero
        if ($mdebug -eq 1) {
		    Write-Host $ficheroborrar
        } else {
            Write-Output "|--> $ficheroborrar" | Out-File -Append $ficherolog
        }
		Remove-Item $bandejarecepcion\$fichero
	}
    if ($mdebug -eq 1) {
    	Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    }

}

#-------------------------------------------------------------#
# Envía notificación por correo.                              #
#                                                             #
#-------------------------------------------------------------#	
Function EnviaNotificacionCorreo
{
	#
    # Enví­a el correo con el resultado del chequeo
    #if ($enviacorreo -eq 1)
    #{
    #Send-MailMessage [-To] <String[]> [-Subject] <String> [[-Body] <String> ] [[-SmtpServer] <String> ] -From <String> [-Attachments <String[]> ] [-Bcc <String[]> ] [-BodyAsHtml] [-Cc <String[]> ] [-Credential <PSCredential> ] [-DeliveryNotificationOption <DeliveryNotificationOptions> {None | OnSuccess | OnFailure | Delay | Never} ] [-Encoding <Encoding> ] [-Port <Int32> ] [-Priority <MailPriority> {Normal | Low | High} ] [-UseSsl] [ <CommonParameters>]

    if ($mdebug -eq 1) {
        Write-Host "."
	    Write-Host ".Envía notificación por correo."
	    Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
        Write-Host "|-> $listdircorreo"
        Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
    } else {
        Write-Output "." | Out-File -Append $ficherolog
	    Write-Output "| Envío notificación por correo." | Out-File -Append $ficherolog
        Write-Output "|- $listdircorreo " | Out-File -Append $ficherolog
        $cuerpocorreo = Get-Content -Path $ficherolog | Out-String
        Send-MailMessage  -To $listdircorreo -Subject "Transmisión EDItran $nomsesion" -SmtpServer $smtpserver -From $smtpfrom -Body $cuerpocorreo -Encoding ([System.Text.Encoding]::UTF8) #-BodyAsHtml 
    }
    #}

}
#-------------------------------------------------------------#
# Cuerpo principal                                            #
#                                                             #
#-------------------------------------------------------------#
if (!$args[0]) 
{
    Write-Host "."
	Write-Host ".Se ha llamado incorrectamente al script."
	Write-Host "."
	Write-Host ".Sintaxis correcta:"
	Write-Host "> post.ps1 SESIONEDITRAN"
} else
{
	$sesion = DatosSesionEDI
	$bandejarecepcion = ConsultaBandejaRec
	$extension = ConsultaExtension
	$cmdnl = ConsultaCmdNL
    #if ($cmdnl.length -gt 2) {
    #    Write-Host "NL: $cmdnl" -ForegroundColor Green
    #} else {
    #    Write-Host "Sin NL." -ForegroundColor Red
    #}
 	$enviafiles = ConsultaEnvio
    if ($enviafiles) {
        $destino = ConsultaProtDestino
        $servdestino = ConsultaServDestino
        $userdestino = ConsultaUserDestino
        $carpdestino = ConsultaCarpDestino
    }
	
	$envcorreo = ConsultaCorreo
	if ($envcorreo) {
		ConsultaDirCorreo
	}

    if ($mdebug -eq 0) {
        $ficherolog = $bandejarecepcion
        $ficherolog += "\log\"
        $ficherolog += $banco
        $ficherolog += $aplicacion
        $ficherolog += $sufijo
        $ficherolog += ".log"
    }
    #
    # Muestra los datos de la sesión
    SalidaConsolaDatosSesion
	#
	# Aplica procedimientos para tratamiento fichero postrecepción
    #
    $directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}

    if ($directorio) {
        #
        # Históricamente, la sesión 8970 no renombra los archivos.
        if ($nomsesion -ne "8970CORARR") {
    	    RenombraFicheros
            #
	        # Tras renombrar los ficheros, es necesario refrescar la variable 'directorio'.
	        $directorio=Get-ChildItem $bandejarecepcion | where {!$_.PsIsContainer}
        }

        #
        # Copia los ficheros renombrados a la carpeta Originales.
        CopiaFicheroOriginales
        #
        # Aplicación NL.
        #
        # No funciona el test de string vacio (if ($cmdnl)) para determinar si hay o no 
        # comando NL, porque seguramente, al recuperar el valorde la base de datos,
        # algún carácter no imprimible le asigna a la variabl. De esta forma, cambio  
        # el test por una comprobación de la longitud; lógicamente, la lóngitud del comando
        # NL es como poco mayor que 3.
	    if ($cmdnl.length -gt 3) {
		    $errornl = AplicaNL
            #Write-Host $errornl
            #
            # Ejecución de NL correcta.
            if ($errornl -eq 0) {
                #
                # Elimino los ficheros originales con extensión old.
                EliminaFicherosOld
                #
                # Envío por FTP/SAMBA
                if ($enviafiles) {
                    switch ($destino) {
                        'FTP' {
                            EnvioFTP
                            break
                        }
                        'SMB' {
                            EnvioSMB
                            break
                        }
                        default {
                            ProtocoloDesconocido
                            break
                        }
                    }
                }
                # 
                # Copia los ficheros en la carpeta Procesados.
                CopiaFicheroProcesados
            } 
            #
            # Ejecución de NL incorrecta.
            else {
                #
                # Envío por FTP/SAMBA
                if ($enviafiles) {
                    switch ($destino) {
                        'FTP' {
                            EnvioFTP
                            break
                        }
                        'SMB' {
                            EnvioSMB
                            break
                        }
                        default {
                            ProtocoloDesconocido
                            break
                        }
                    }                
                }
            }
	    } 
        # 
        # No se aplica NL
        else { 
            #
            # Envío por FTP/SAMBA
            if ($enviafiles) {
                switch ($destino) {
                    'FTP' {
                        EnvioFTP
                        break
                    }
                    'SMB' {
                        EnvioSMB
                        break
                    }
                    default {
                        ProtocoloDesconocido
                        break
                    }
                }
            }
	    }
        #
        # Tras tratar el fichero ó ficheros recibidos limpio la bandeja de recepción
        # y envío notificación por correo (si procede).
        LimpiaBandejaRecepcion
	    if ($envcorreo) {
		    EnviaNotificacionCorreo
	    }
    } else {
        if ($mdebug -eq 1) {
            Write-Host "."
            Write-Host ".No hay ficheros en la bandeja de recepción."
            Write-Host "|~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~|" -foreground black
        } else {
            Write-Output "." | Out-File -Append $ficherolog
    	    Write-Output "| No hay ficheros en la bandeja de recepción." | Out-File -Append $ficherolog
        }
    }
}
# 
# Fin del script
