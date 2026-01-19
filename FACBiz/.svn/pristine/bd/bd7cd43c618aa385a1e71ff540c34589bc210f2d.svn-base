#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizAprobacion as BizFacComprobaTer
**************************************************************************************
* JJVB 20050116                                                                       
*               A P R O B A C I Ó N   D E   C O M P R O B A N T E S  D E  3 r o s .   
*                                                                                     

**************************************************************************************
* Propiedades de uso interno                                                          
* DEBEN ESPECIFICARSE EN CADA SUBCLASE                                                

	NomEntidad = "ComprobaTerAprobacion"
	DataServer = "FAC"
	PrefijoSp  = "FACComprobaTer_"
	CampoIdInterno = "IdFact"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFacProv_"
	UsaManliba = .T.

	Protected Estado
	Protected Pais
	Protected Aplicacion
	Protected lcXmlArtiId
	Protected ResAux 			&& Para no "ensuciar" el Res original.                              
	Protected NroErrorSalida 	&& Es el Nro de error cuando lo fuerzo por un error de validacion   
								&& solamente y asi en la pantalla setea y pregunta por ese error asi
								&& o muestra un errwarning o un mensaje                             
	NroErrorSalida = 15

	Protected TipoDocumento 	&& Para ver que tipo de documento de la OC es.
	TipoDocumento = ''

	Protected PD && Para ver que tipo de documento de la OC es.
	PD = ''

	Protected CodigoPais








*--*		*===================================================================
*--*		Function i_AprobarFacturasTerc (lnIdTipoComp, lnIdb, lnIdFact)
*--*			Local loRsTotalFijo, loRsTotalVar 
*--*			Local lnTotalFacturado, lnIVAExento, lnCP, lnIva, lnIdEmpOrigen, lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta, lnIdRegionOrigen 
*--*				
*--*			This.Res.SetFormat("DS.ADO")
*--*			
*--*			*--Traigo los datos de la valorizacion
*--*			This.LeerCompletoApr(lnIdTipoComp, lnIdb, lnIdFact)				

*--*			If This.IsOk
*--*				loRS 		  = This.Res.GetRS(This.NomTabla)
*--*				loRsVar 	  = This.Res.GetRS("ComproTerArtiVar")
*--*				loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")
*--*				loRsTotalVar  = This.Res.GetRS("ComproTerTotalVar")
*--*				loRsMot       = This.Res.GetRS("ComproTerMotivo")
*--*			Endif
*--*					
*--*			*====Parámetros para el asiento
*--*			If This.IsOk
*--*				lnIdEmpOrigen    = loRs.Fields("IdEmpresa").Value
*--*				lnIdRegionOrigen = loRs.Fields("IdRegion").Value
*--*				lnIdTipoCompDet  = loRs.Fields("idTipoCompDet").Value 
*--*				lnTotalFacturado = loRsTotalFijo.Fields("totalimpbase").Value
*--*				lnIVAExento      = loRsTotalFijo.Fields("ivaexentoimpbase").Value
*--*				lnCP             = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
*--*				lnIva            = loRsTotalFijo.Fields("ivaimpbase").Value
*--*				lnImpInt         = loRsTotalFijo.Fields("impintimp").Value
*--*				lnCuenta         = loRsMot.Fields("idCuenta").value
*--*				lnSubCuenta      = loRsMot.Fields("idSubCuenta").value
*--*			ENDIF
*--*			
*--*			*-- traigo el idb de la administración
*--*			If This.IsOk
*--*				lnIdbAdm = This.ObtenerAdminReg(lnIdEmpOrigen, lnIdRegionOrigen)
*--*			Endif
*--*			
*--*			*====Creo el asiento
*--*			If This.IsOk
*--*				lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen, lnIdbAdm, lnIdTipoCompDet, lnTotalFacturado, ;
*--*															  lnIVAExento, lnCP, lnIva, lnCuenta, lnImpInt, lnSubCuenta ,"S")
*--*			Endif

*--*			*-- Creo la ctaCte: Te sube al Res un Rs de la CtaCte
*--*			If This.IsOK
*--*				This.PrepararCtaCteCli()	
*--*			Endif
*--*			
*--*			*-- Levanta el Res modificado y vuelve a realizar el SAVE...
*--*				If This.IsOk And !Empty(This.CampoIdInterno)
*--*					This.Res.ReqFormats     = 'DS.ADO'
*--*					This.Res.ReqFormatsUpda = 'UP.ADO'
*--*					lcXml = This.Res.Save(This.NomEntidad,"CtaCteCliente")
*--*				Endif
*--*					
*--*			If This.IsOk
*--*				lcRet = T_AprobarFacturasTerc(lcXml,lcXmlAsiento)
*--*			Endif		
*--*				
*--*			loRsTotalFijo	= Null
*--*			loRsTotalVar	= Null
*--*			RsMot			= Null
*--*			loRS 			= Null
*--*			loRsVar			= Null
*--*			loRsFijo 		= Null
*--*			loRsVar 		= Null
*--*			loRsSS 			= Null

*--*			Return Iif(This.IsOk, lcRet, Null)
*--*			
*--*		ENDFUNC
*--*		*==================================================================

*--*		*==================================================================
*--*		Function T_AprobarFacturasTerc(lcXml, lcXmlAsiento)
*--*			Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
*--*			Local lcRet

*--*			lcRet = Null

*--*			*-- prepara datos y subentidades
*--*			ForzarSubEnt = "ComproTerTotal, ComproTerDoc, ComproTerMotivo, Comprotertotalcont"
*--*			
*--*			If This.XmlToRes(lcXml)
*--*				This.PrepararSubEnt()
*--*			Endif

*--*			*-- revalida
*--*			If This.IsOk
*--*				This.revalidar(betipovalinse)
*--*			Endif

*--*			*-- Obtengo y grabo el número legal (NroFactura)
*--*			With This.Res.GetRS(This.NomTabla)
*--*				If .RecordCount > 0
*--*					lnIdTipoCompDet 	= .Fields("IdTipoCompDet").Value
*--*					lnPrefijo			= .Fields("Prefijo").Value

*--*					If Not Empty(lnPrefijo)
*--*						lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
*--*					Endif

*--*					If This.IsOk
*--*						.Fields("NroFactura").Value	= lnNumLegal
*--*						.Fields("Estado").value = "A"
*--*					Endif
*--*				Endif
*--*			Endwith

*--*			If This.IsOk
*--*				This.Modificar()
*--*			Endif
*--*			
*--*			*-- grabo el asiento
*--*			If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
*--*				With This.CrearNuevaEnt("ASCAsiento")
*--*					.InsertarAsientos(lcXmlAsiento)
*--*					If Not .IsOk
*--*						This.Err.SetFrom( .Err, .Err.Value)
*--*					Endif
*--*				Endwith
*--*			Endif

*--*			If This.IsOk
*--*				If This.Res.IsTable("CtaCteCliente")
*--*					Local loRsCtaCte
*--*						*--Actualizo si es que corresponde
*--*						If This.IsOk
*--*							loRsCtaCte = this.res.getrs("CtaCteCliente")	
*--*							loRsCtaCte.Fields("NroCompExt").Value = lnNumLegal
*--*							lcXmlCtaCte = This.Res.Save("CtaCteCliente")	
*--*						
*--*							*--Inserto en la CtaCte	
*--*							If This.isOk
*--*								With This.CrearNuevaEnt('CtaCteCliente')
*--*									.i_Insertar(lcXmlCtaCte)
*--*									If Not.IsOk
*--*										This.Err.SetFrom(.Err)
*--*									ENDIF
*--*								ENDWITH
*--*							ENDIF
*--*						ENDIF
*--*					loRsCtaCte = Null
*--*				ENDIF
*--*			ENDIF		
*--*			
*--*			RETURN iif(This.isok, lnNumLegal, Null)
*--*		ENDFUNC
*--*		*==================================================================



	*===================================================================
	Function i_AprobarFacturas (lcXml,lnIdEmpresa,lnIdRegion)
	*===================================================================
	Local Myres as Object
	Local lnSaldo, lnIdCAnt, lnAnt, lnArrastre, lcXmlRet , loEntCtaCte, lnIdSucAnt

		myres = This.Global.GetResource()
		myres.DefaultTableType = "C"
		myres.SetTableDef(0,,,"Facturas", "IdTipoComp I, CC I, idb I, IdFact I, IdCliente I, IdSucursal I, Importe Y, TS C(24), Generado C(1)" )
		myres.Load(lcXml) 
		myres = null

		Select Facturas
		Index on STR(IdCliente,6) + STR(IdSucursal,2) TAG Ppal
		lnIdCAnt 	= 0
		lnIdSucAnt	= 0
		lnArrastre 	= 0

		scan
			if lnIdCAnt <> Facturas.IdCliente or lnIdSucAnt<> Facturas.IdSucursal
				lnIdCAnt 	= Facturas.IdCliente 
				lnIdSucAnt	= Facturas.IdSucursal
				lnArrastre 	= 0
			endif

			loEntCtaCte = This.CrearNuevaEnt("CtaCte")
			If Not This.isok
				This.err.SetFrom(loEntCtaCte.err, loEntCtaCte.err.Value)
			Endif

			IF this.isok
				lnSaldo = VAL(loEntCtaCte.i_ListarDeuda_FC(lnIdEmpresa, lnIdRegion, Facturas.Idcliente, Facturas.IdSucursal,"N") )
			endif	

			IF this.isok
				if - lnSaldo > Facturas.Importe + lnArrastre 
					This.CambiarEstado(Facturas.IdTipoComp, Facturas.idb, Facturas.IdFact, "W", Facturas.Ts)
					IF This.isok
						replace Facturas.Generado With "A"
						lnArrastre = lnArrastre + Facturas.Importe
					ENDIF
				ELSE
					This.CambiarEstado(Facturas.IdTipoComp, Facturas.idb, Facturas.IdFact, ESTADO_FACTER_APROBADA, Facturas.Ts)
					IF This.isok
						replace Facturas.Generado With ESTADO_FACTER_APROBADA
					ENDIF
				Endif
			endif
		Endscan

		lcXmlRet = null
		loEntCtaCte = null 
		
		IF this.isok
			Myres = This.Global.GetResource()
			Myres.DefaultTableType = "C" 
			Myres.ReqFormats = "TS.ATT" 
			Myres.AddCursor("Facturas") 
			lcXmlRet = myres.Save()
		endif

		 Myres = null
		
		Return lcXmlRet
	EndFunc


	*===================================================================
	Function CambiarEstado(lnIdTipoComp,lnIdb,lnIdFact,lcEstado,lcTs)
	*===================================================================
		If Not This.procejecutar("CambiarEstado", lnIdTipoComp, lnIdb, lnIdFact, lcEstado, lcTs)
			This.Err.setfrom( This.Err, This.Err.Value)
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
		
	*===================================================================
	Function i_CambiarEstadoXML(lcXml,lcTag,lcEstado)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not This.procejecutar("CambiarEstadoX", lcXml, lcTag, lcEstado)
			This.err.setnew( , 'No se pudo actualizar el estado')
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_CambiarEstadoconLog(lnidTipoComp,lnidb,lnIdFact,lcEstado,lcTs,lcXML)
	*===================================================================
		LOCAL lcResult
		lcResult = This.InvocarT("t_CambiarEstadoconLog",lnidTipoComp, lnidb, lnIdFact, lcEstado, lcTs, lcXML)
		Return lcResult
	endfunc

	*===================================================================
	Function t_CambiarEstadoconLog(lnidTipoComp, lnidb, lnIdFact, lcEstado, lcTs, lcXML)
	*===================================================================
		This.CambiarEstado(lnidTipoComp, lnidb, lnIdFact, lcEstado, lcTs)		
		if This.isok
	 		This.LogAutorizaDb(lnIdTipoComp, lnIdb, lnIdFact, lcEstado, lcXML)
		Endif			

		Return Iif(This.IsOk,'',Null)
	endfunc






*===================================================================

Enddefine


**************************************************************************************
Define Class Aprobacion As cwrapper OlePublic
**************************************************************************************
*===============================================================================================================

	*===================================================================
	Function AprobarFacturas(lcXmlErr,lcterminal,lcreqformats,lcXml,lnIdEmpresa,lnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_AprobarFacturas(lcXml,lnIdEmpresa,lnIdRegion)     	;
			))
	ENDFUNC
	
	*===================================================================
	Function CambiarEstadoconLog(lcXmlErr,lcterminal,lcreqformats,lnidTipoComp,lnidb,lnIdFAct,lcEstado,lcTS,lcXML)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_CambiarEstadoconLog(lnidTipoComp,lnidb,lnIdFAct,lcEstado,lcTS, lcXML) 	;
			))
	ENDFUNC
		
	*===================================================================
	Function CambiarEstadoXML(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag,lcEstado)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_CambiarEstadoXml(lcXml,lcTag,lcEstado);
			))
	ENDFUNC
	

Enddefine