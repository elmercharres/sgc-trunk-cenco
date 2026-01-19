#Include "GeneralSha\Libs\Wconnect.H"
#Include "GeneralSha\Libs\Comun.H"
*-----------------------------------------------------------------------------------
Define Class cMail As cBase
*-----------------------------------------------------------------------------------
	Hidden cCliente
	Hidden lIniciado	
	Hidden oMailDb	
	Hidden oSession	
	Hidden oMailDoc	
	Hidden oAttachMe
	cCliente	=	Null
	lIniciado= .F.
	oMailDb	=	Null
	oSession	=	Null
	oMailDoc	=	Null
	oAttachMe=	Null
*-----------------------------------------------------------------------------------
	Procedure Init()
	If DoDefault() Then
		This.VerCliente()
	Endif
	Endproc

*-----------------------------------------------------------------------------------
	Procedure NuevoMail(tcSubject, tcRecipients, tcBody)
	With This
		If Type('tcrecipients')<>'C' Then
			.err.setnew(,'Debe especificar destinatarios')
			.crearMail()
			Return
		Endif
		If Type('.omaildoc')<>'O' Then
			.crearMail()
		Endif
		If Not .lIniciado Then
			.InstanciarCliente()
		Endif
		If .IsOk Then
			.SetProps(tcSubject, tcRecipients, tcBody)
		Endif
	Endwith
	Endproc

*-----------------------------------------------------------------------------------
	Procedure Send(tcSubject, tcRecipients, tcBody)

	With This
		If Not .lIniciado Then
			.InstanciarCliente()
		Endif
		If .IsOk And (Not Empty(tcRecipients)) Then
			If .SetProps(tcSubject, tcRecipients, tcBody) And .IsOk Then
				If This.IsOk Then
					If .cCliente = "EXCHANGE" Then
						.err.Eval('lvp1.Send()',.oMailDoc)
					Else
						.err.Eval("lvp1.Send(0,'')",.oMailDoc)
					Endif
				Endif
			Endif
		Else
			If Empty(.err.msg) Then
				.err.setnew(,'Debe especificar destinatarios')
				.crearMail()
			Endif
		Endif
	Endwith
	Endproc

*-----------------------------------------------------------------------------------
	Procedure AgregarAttach(tcPathFile)

	With This
		If Not.lIniciado Then
			.InstanciarCliente()
		Endif
		If .IsOk Then
			If File(tcPathFile) Then
				If .cCliente = "EXCHANGE" Then
					.oMailDoc.Attachments.Add(tcPathFile,1,10,Justfname(tcPathFile))
				Else
					If Not .oMailDoc.HasEmbedded Then
						.oAttachMe = .oMailDoc.CreateRichTextItem('AttachMent')
						.oAttachMe.EmbedObject(1454, "", tcPathFile,Justext(tcPathFile))
					Endif
				Endif
			Else
				.err.setnew(,'No existe el archivo a attachar: ' + tcPathFile)
				.crearMail()
			Endif
		Endif
	Endwith
	Endproc

*-----------------------------------------------------------------------------------
	Procedure Mostrar()
	If Type('this.omaildoc') <> 'O' Then
		this.crearMail()
	Endif
	If This.cCliente = "EXCHANGE" Then
		This.oMailDoc.Display
	Else
		This.MostrarMailLotus()
	Endif
	Endproc


*-----------------------------------------------------------------------------------
	Hidden Function SetProps(tcSubject, tcRecipients, tcBody)
	Local Array laRecipient[1]
	Local loTest

	Alines( laRecipient, Strtran(Strtran(tcRecipients,',',';'),";",Chr(13)) )
	With This
		If (Type('.oMailDoc.Subject') = "U")
			.NuevoMail(tcSubject, tcRecipients, tcBody)
			Return
		Endif
		If Not Empty(tcSubject) Then
			.oMailDoc.Subject = tcSubject
		Endif
		If Not Empty(tcRecipients) Then
			If .cCliente = "EXCHANGE" Then
				For i = 1 To Alen(laRecipient,1)
					loTest = .oMailDoc.recipients.Add ( laRecipient[i])
					If Not loTest.Resolve
						.err.setnew(,laRecipient[i]+' no es una direccion valida')
						.crearMail()
						Exit
					Endif
				Next
			Else
				.oMailDoc.AppendItemValue( "SendTo", @laRecipient )
			Endif
		Endif
		If Not Empty(tcBody) Then
			.oMailDoc.Body = tcBody
		Endif
	Endwith

*-----------------------------------------------------------------------------------
	Hidden Procedure VerCliente()

	oReg = Createobject('WWAPI')
	If Empty(nvl(oReg.readregistrystring(HKEY_LOCAL_MACHINE,"SOFTWARE\lotus\notes",'description',0),''))
		This.cCliente = 'EXCHANGE'
	Else
		This.cCliente = 'LOTUS'
	Endif

	Endproc

*-----------------------------------------------------------------------------------
	Procedure crearMail()
	With This
		If .IsOk And (.lIniciado) Then
			If .cCliente = "EXCHANGE" Then
				.oMailDoc = .err.Eval("lvp1.CreateItem(0)",This.oSession)
				If .IsOk
					.lIniciado = .T.
				Endif
			Else
				.oMailDoc= .err.Eval([lvp1.CreateDocument],.oMailDb)
				If .IsOk Then
					.oMailDoc.Form = "Memo"
				Endif
			Endif
		Endif
	Endwith

	Endproc

*-----------------------------------------------------------------------------------
	Procedure InstanciarCliente()
	With This
		If .cCliente = "EXCHANGE" Then
			.oSession = .err.Eval("CreateObject('OutLook.Application')")
			.lIniciado = .T.
			.crearMail()
		Else
			.oSession = .err.Eval("CreateObject([Notes.NotesSession])")
			If .IsOk Then
				.oMailDb = .err.Eval([lvp1.GETDATABASE("", "")],.oSession)
				If .IsOk Then
					If  !(.oMailDb.IsOpen) Then
						.err.Eval([lvp1.OpenMail],.oMailDb)
					Endif
					.lIniciado = .T.
					.crearMail()
				Endif
			Endif
		Endif
	Endwith

*-----------------------------------------------------------------------------------
Procedure MostrarMailLotus
This.err.setnew(,'En construccion')
This.crearMail()
Endproc

Enddefine

