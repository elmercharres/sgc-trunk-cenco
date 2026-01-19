*==================================================================================
* Gabriel Lavini - 04/04/2012
* cCDOMail.prg: Clase para el envio de mails
*==================================================================================
#Include "GeneralSha\Libs\Comun.H"

#Define CDOSendUsing 2
#Define CDOSMTPConnectionTimeOut 10

Define Class cCDOMail As cBase
	Hidden SMTPServer, SMTPServerPort, SMTPAuthenticate, SendUserName, SendPassword, SMTPUseSSL
	Hidden MailFrom, MailTo, MailCC, MailBCC, Subject, TextBody
	Hidden CDOMail
	
	SMTPServer = ""
	SMTPServerPort = 25
	SMTPAuthenticate = .F.
	SendUserName = ""
	SendPassword = ""
	SMTPUseSSL = .F.
	
	MailFrom = ""
	MailTo = ""
	MailCC = ""
	MailBCC = ""
	Subject = ""
	TextBody = ""
	
	CDOMail = null
	
	*==============================================================================
	* Propiedades
	*==============================================================================
	Procedure SetSMTPServer(tcSMTPServer)
		This.SMTPServer = tcSMTPServer
	EndProc
	Procedure GetSMTPServer()
		Return This.SMTPServer
	EndProc

	Procedure SetSMTPServerPort(tnSMTPServerPort)
		This.SMTPServerPort = tnSMTPServerPort
	EndProc
	Procedure GetSMTPServerPort()
		Return This.SMTPServerPort
	EndProc

	Procedure SetSMTPAuthenticate(tlSMTPAuthenticate)
		This.SMTPAuthenticate = tlSMTPAuthenticate
	EndProc
	Procedure GetSMTPAuthenticate()
		Return This.SMTPAuthenticate
	EndProc

	Procedure SetSendUserName(tcSendUserName)
		This.SendUserName = tcSendUserName
	EndProc
	Procedure GetSendUserName()
		Return This.SendUserName
	EndProc

	Procedure SetSendPassword(tcSendPassword)
		This.SendPassword = tcSendPassword
	EndProc
	Procedure GetSendPassword()
		Return This.SendPassword
	EndProc

	Procedure SetSMTPUseSSL(tlSMTPUseSSL)
		This.SMTPUseSSL = tlSMTPUseSSL
	EndProc
	Procedure GetSMTPUseSSL()
		Return This.SMTPUseSSL
	EndProc

	Procedure SetMailFrom(tcMailFrom)
		This.MailFrom = tcMailFrom
	EndProc
	Procedure GetMailFrom()
		Return This.MailFrom
	EndProc

	Procedure SetMailTo(tcMailTo)
		This.MailTo = tcMailTo
	EndProc
	Procedure GetMailTo()
		Return This.MailTo
	EndProc

	Procedure SetMailCC(tcMailCC)
		This.MailCC = tcMailCC
	EndProc
	Procedure GetMailCC()
		Return This.MailCC
	EndProc

	Procedure SetMailBCC(tcMailBCC)
		This.MailBCC = tcMailBCC
	EndProc
	Procedure GetMailBCC()
		Return This.MailBCC
	EndProc

	Procedure SetSubject(tcSubject)
		This.Subject = tcSubject
	EndProc
	Procedure GetSubject()
		Return This.Subject
	EndProc

	Procedure SetTextBody(tcTextBody)
		This.TextBody = tcTextBody
	EndProc
	Procedure GetTextBody()
		Return This.TextBody
	EndProc
	
	*==============================================================================
	* Init
	*==============================================================================
	Procedure Init()
		If Not DoDefault()
			Return .F.
		EndIf
		
		This.CDOMail = This.Err.Eval("CreateObject('CDO.Message')")

		Return This.IsOk
	EndProc

	*==============================================================================
	* ReleaseMembers
	*==============================================================================
	Procedure ReleaseMembers()
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el codigo necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		This.CDOMail = Null  && no lo creo => no le invoca Release
		DoDefault()
	EndProc
	
	*==============================================================================
	* Enviar Mail
	*==============================================================================
	Procedure SendMail()

		If Not This.Validate()
			Return .F.
		EndIf
		
		*Indica el servidor Smtp para poder enviar el Mail (puede ser el nombre del servidor o su direccion IP)
		If This.IsOk
		    This.Err.Do("lvP1.Configuration.Fields('http://schemas.microsoft.com/cdo/configuration/smtpserver') = lvP2", This.CDOMail, This.SMTPServer)
	    EndIf
	    
	    *Indica el mecanismo a usar para enviar el Mail (cdoSendUsingPickup (1) - cdoSendUsingPort (2) - cdoSendUsingExchange (3))
		If This.IsOk
		    This.Err.Do("lvP1.Configuration.Fields('http://schemas.microsoft.com/cdo/configuration/sendusing') = lvP2", This.CDOMail, CDOSendUsing)
	    EndIf
	    
	    *Indica el Puerto del servidor (por defecto se usa el puerto 25)
		If This.IsOk
		    This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/smtpserverport') = lvP2", This.CDOMail, This.SMTPServerPort)
	    EndIf
	    
	    *Indica el tipo de autentificacion con el servidor de correo El valor 0 no requiere autentificarse, el valor 1 es con autentificacion
		If This.IsOk
			This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/smtpauthenticate') = lvP2", This.CDOMail, Iif(This.SMTPAuthenticate, 1, 0))
	    EndIf
		
		*Tiempo maximo de espera en segundos para la conexion
		If This.IsOk
		    This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout') = lvP2", This.CDOMail, CDOSMTPConnectionTimeOut)
	    EndIf
	    
	    *Configura las opciones para el login en el SMTP
		If This.IsOk
		    If This.SMTPAuthenticate Then
				*Id de usuario del servidor Smtp 
			    This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/sendusername') = lvP2", This.CDOMail, This.SendUserName)
			    
				*Password de la cuenta
				If This.IsOk
					This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/sendpassword') = lvP2", This.CDOMail, This.SendPassword)
				EndIf
			
				*Indica si se usa SSL para el envio
				If This.IsOk
					This.Err.Do("lvP1.Configuration.Fields.Item('http://schemas.microsoft.com/cdo/configuration/smtpusessl') = lvP2", This.CDOMail, This.SMTPUseSSL)
				EndIf
			EndIf
		EndIf
		
		*Estructura del mail

		*Direccion del remitente
		If This.IsOk
			This.Err.Do("lvP1.From = lvP2", This.CDOMail, This.MailFrom)
	    EndIf

		*Direccion del destinatario
		If This.IsOk
			This.Err.Do("lvP1.To = lvP2", This.CDOMail, This.MailTo)
	    EndIf

		*Direccion del destinatario con copia
		If This.IsOk
			This.Err.Do("lvP1.CC = lvP2", This.CDOMail, This.MailCC)
	    EndIf

		*Direccion del destinatario con copia oculta
		If This.IsOk
			This.Err.Do("lvP1.BCC = lvP2", This.CDOMail, This.MailBCC)
	    EndIf
    
		*Asunto del mensaje
		If This.IsOk
			This.Err.Do("lvP1.Subject = lvP2", This.CDOMail, This.Subject)
	    EndIf
    
		*Cuerpo del mensaje
		If This.IsOk
			This.Err.Do("lvP1.TextBody = lvP2", This.CDOMail, This.TextBody)
	    EndIf
    
	    *Actualiza los datos antes de enviar
		If This.IsOk
	    	This.Err.Do("lvP1.Configuration.Fields.Update()", This.CDOMail)
	    EndIf
    	
		*Envia el email
		If This.IsOk
	    	This.Err.Do("lvP1.Send()", This.CDOMail)
	    EndIf
    	
		Return This.IsOk
	EndProc

	*==============================================================================
	* Validar
	*==============================================================================
	Hidden Procedure Validate()
		
		If Empty(This.SMTPServer)
			This.Err.SetNew(-1, "No se ha indicado el servidor de SMTP.")
		EndIf
		
		If This.IsOk And Empty(This.SMTPServerPort)
			This.Err.SetNew(-1, "No se ha indicado el puerto del servidor de SMTP.")
		EndIf
		
		If This.IsOk And This.SMTPAuthenticate
			If Empty(This.SendUserName) Or Empty(This.SendPassword)
				This.Err.SetNew(-1, "No se ha indicado Usuario y Clave del servidor de SMTP.")
			EndIf
		EndIf
		
		If This.IsOk And Empty(This.MailTo)
			This.Err.SetNew(-1, "No se ha indicado la dirección del Destinatario.")
		EndIf
		
		If This.IsOk And Empty(This.MailFrom)
			This.Err.SetNew(-1, "No se ha indicado la dirección del Remitente.")
		EndIf
		
		Return This.IsOk
	EndProc

EndDefine
