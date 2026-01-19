#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizFacComprobaTer As BizFACCabValorizacion
**************************************************************************************
* Propiedades de uso interno
* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "ComprobaTer"
	DataServer = "FAC"
	PrefijoSp  = "FACComprobaTer_"
	CampoIdInterno = "IdFact"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFacProv_"
	UsaManliba = .T.

*	autogenerarmsgbts = .T.

	ForzarSubEnt = "ComproTerTotal,ComproTerDoc,ComproTerMotivo,Comprotertotalcont,ComprobaterTotalIVA"
	IdTipoComp = 0
	lnCifraPrefijo = 5
	Protected Estado

	Protected Pais
	Protected Aplicacion

*
	Protected lcXmlArtiId
*

* Array de nombres de las subentidades POSIBLES
	Protected nomsubent[5]
	nomsubent[1] = "ComproTerTotal"
	nomsubent[2] = "ComproTerDoc"
	nomsubent[3] = "ComproTerMotivo"
	nomsubent[4] = "Comprotertotalcont"
	nomsubent[5] = "ComprobaterTotalIVA"	
	
	Protected ResAux && Para no "ensuciar" el Res original.
	Protected NroErrorSalida && Es el Nro de error cuando lo fuerzo por un error de validacion
&& solamente y asi en la pantalla setea y pregunta por ese error asi
&& o muestra un errwarning o un mensaje
	NroErrorSalida = 15

	Protected TipoDocumento && Para ver que tipo de documento de la OC es.
	TipoDocumento = ''

	Protected PD && Para ver que tipo de documento de la OC es.
	PD = ''

	Protected CodigoPais


*===================================================================
	Function i_LeerCompleto(lnIdTipoComp, lnIdb, lnIdFact)
*===================================================================
* Devuelve una entidad existente con sus detalles
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*-- Lee cabecera
	This.Leer(lnIdTipoComp, lnIdb, lnIdFact)

*-- Lee detalle
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[1] )  && crea subentidad, le asocia Res, etc
			If Not .LeerN(lnIdTipoComp, lnIdb, lnIdFact)
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[2] )  && crea subentidad, le asocia Res, etc
			If Not .LeerN(lnIdTipoComp, lnIdb, lnIdFact)
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
		
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[3] )  && crea subentidad, le asocia Res, etc
			If Not .LeerN(lnIdTipoComp, lnIdb, lnIdFact)
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[4] )  && crea subentidad, le asocia Res, etc
			If Not .LeerN(lnIdTipoComp, lnIdb, lnIdFact)
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif


*-- retorna XML
	Return Iif(This.IsOk, This.Res.Save(), Null)
Endfunc

*===================================================================
	Function i_NuevoCompleto()
*===================================================================
	This.NuevoCompleto()
*-- retorna XML
	Return Iif(This.IsOk, This.Res.Save(), Null)

*===================================================================
	Function NuevoCompleto()
*===================================================================
* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*-- Lee cabecera
	This.Nuevo()

*-- Lee detalle
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[1] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()  && estructura vacía de detalles
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[2] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()  && estructura vacía de detalles
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	

	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[3] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[4] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	
		If This.IsOk
		With This.CrearSubEnt( This.nomsubent[5] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif

	Return This.IsOk
Endfunc

*===================================================================
	Function NuevoCompletoInterco()
*===================================================================
* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*-- Lee cabecera
	This.Nuevo()

*-- Lee detalle
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[1] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoVInterco()  && estructura vacía de detalles
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	ENDIF
	
			*-- Lee detalle
	If This.IsOk
		With This.CrearSubEnt( This.NomSubEnt[2] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()  && estructura vacía de detalles
				This.Err.SetFrom( .Err)
			EndIf 
		EndWith
	EndIf
	
	
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[3] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[4] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[5] )  && crea subentidad, le asocia Res, etc
			If Not .NuevoV()
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	
	
	*--Seba por ahora lo dejo como esta
	
&&		If This.IsOk
&&			With This.CrearSubEnt( This.nomsubent[3] )  && crea subentidad, le asocia Res, etc
&&				If Not .NuevoV()
&&					This.Err.SetFrom( .Err)
&&				Endif
&&			Endwith
&&		Endif
&&		If This.IsOk
&&			With This.CrearSubEnt( This.nomsubent[4] )  && crea subentidad, le asocia Res, etc
&&				If Not .NuevoV()
&&					This.Err.SetFrom( .Err)
&&				Endif
&&			Endwith
&&		Endif

	Return This.IsOk
Endfunc

*===================================================================
	Function ObtenerIdInterno()
*===================================================================
	Local loRS As ADODB.RecordSet

	loRS = This.Res.GetRS(This.NomTabla)
	With This.CrearNuevaEnt('contador')
		If Not .IsOk
			This.Err.SetFrom( .Err, .Err.Value)
		Else
			This.Idb = loRS.Fields("Idb").Value
*-- Obtiene Nro de FACdContadores
			This.idinterno = .ObtenerIdFact(This.Idb, This.IdTipoComp)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endif
	Endwith
	loRS = Null

	Return This.IsOk
Endfunc

*===================================================================
	Function i_insertar(lcXml,lcPais ,lcTipo) 
*===================================================================


	Local loRS As ADODB.RecordSet, loRsArt As ADODB.RecordSet
	Local loRsFijo As ADODB.RecordSet, loRsVar As ADODB.RecordSet
	Local loRsTotalFijo As ADODB.RecordSet, loRsTotalVar As ADODB.RecordSet
	Local loRsSS As ADODB.RecordSet
	Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo
	Local lcResult, lcRet
	Local lcXml, lcXmlStock, lcXmlAsiento
	Local lnIdb, lnIdTipo, llGeneraMoviStock ,loRsMot

	Local lnporcIVA, lnSSant, lnSumaSs, lnSumaSSB, lnSumaTotal, lnSumaTotalB, lnIva, lnIvaB
	This.CodigoPais = lcPais

	*-- prepara datos y subentidades
	If This.XmlToRes(lcXml)
		This.PrepararSubEnt()
	Endif

	If This.IsOk
		loRS 		= This.Res.GetRS(This.NomTabla)
		loRsArt 	= This.Res.GetRS("ComproTerArti")
		loRsFijo 	= This.Res.GetRS("ComproTerArtiFijo")

		loRsVar 	= This.Res.GetRS("ComproTerArtiVar")

		loRsSS 		= This.Res.GetRS("ComproTerTotalSS")
		loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")

		loRsTotalVar = This.Res.GetRS("ComproTerTotalVar")
		loRsMot      = This.Res.GetRS("ComproTerMotivo")
	ENDIF
	
	*--Guardo un xml de los artículos antes que sufra updates para luego controlar el stock	
	xmlAux = this.res.save("ComproTerArti")

	*-- tomo algunos datos y cargo otros
	If This.IsOk And loRS.RecordCount > 0 then
		This.IdTipoComp = loRS.Fields("IdTipoComp").Value
		lnIdEmpresa		= loRS.Fields("IdEmpresa").Value
		lnIdRegion 		= loRS.Fields("IdRegion").Value
		lnIdb 			= loRS.Fields("Idb").Value

		loRS.Fields("Emision").Value 	= "A"
		loRS.Fields("Estado").Value 	= ESTADO_FACTER_GENERADA
		loRS.Fields("Origen").Value 	= lcTipo
		
	
		loRS.Fields("MontoPendiente").Value        = loRsTotalFijo.Fields("totalimp").Value
		loRS.Fields("MontoOriginal").Value 	       = loRsTotalFijo.Fields("totalimp").Value
		loRsTotalFijo.Fields("totalimpBase").Value = loRsTotalFijo.Fields("totalimp").Value
	
		loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = loRsTotalFijo.Fields("CBrutoImp").Value
		loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = loRsTotalFijo.Fields("CPrecioImp").Value
		loRsTotalFijo.Fields("CFactImpBase").Value 		 = loRsTotalFijo.Fields("CFactImp").Value
		loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = loRsTotalFijo.Fields("CFactSImpImp").Value
		loRsTotalFijo.Fields("CNetoImpBase").Value 		 = loRsTotalFijo.Fields("CNetoImp").Value 
		loRsTotalFijo.Fields("RecImpBase").Value 		 = loRsTotalFijo.Fields("RecImp").Value 
		loRsTotalFijo.Fields("RecFinImpBase").Value 	 = loRsTotalFijo.Fields("RecFinImp").Value
		loRsTotalFijo.Fields("OtrosGastosImpBase").Value = loRsTotalFijo.Fields("OtrosGastosImp").Value
		loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = loRsTotalFijo.Fields("DtoCajaImp").Value
		loRsTotalFijo.Fields("IVAImpBase").Value 		 = loRsTotalFijo.Fields("IVAImp").Value 
		loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = loRsTotalFijo.Fields("IVAExentoImp").Value
	
	 

	Endif

	*-- traigo el idb de la administración
	If This.IsOk
		lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
	Endif

	*-- traigo el prefijo
	If This.IsOk
	*-- Se obtiene el prefijo del cc y no el de administración
		*--lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm)		
		lnPrefijo = This.ObtenerPrefijoInterno(lnIdb)
	*-- cargo el prefijo
		If This.IsOk
			loRS.Fields("Prefijo").Value = lnPrefijo
		Endif
	Endif

*-- obtengo el IVA
	If This.IsOk
		lnporcIVA = This.ObtenerIva()
	Endif

*-- Para recuperar el IdInterno ...
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.ObtieneyReemplazaIdInterno()
	Endif

*!* EM Ini Código Temporal Valorización !!!
* Comentado para la subida del 20/01/2003
*!*			If This.IsOk
*!*				This.TraerImpuestosEmpresa(lnIdEmpresa)
*!*				If This.IsOk
*!*					lcPercepcionIVA = This.ObtenerMarcaPercepcionIVA()
*!*					lcRetencionIVA = This.ObtenerMarcaRetencionIVA()
*!*				EndIf
*!*			EndIf
*!*
*!*			If This.IsOk
*!*				This.lcXmlArtiId = This.GenerarXmlArtiId()
*!*			EndIf

*!*			If This.IsOk
*!*				This.TraerAtribArticulos(lnIdEmpresa, lnIdRegion)
*!*			EndIf

*!*			If This.IsOk
*!*				This.TraerImpArticulos(lcPercepcionIVA, lcRetencionIVA)
*!*			EndIf
* Fin Comentado para la subida del 20/01/2003





	*--------------------
	*--    ASIENTO 
	*--------------------
	Local lnTotalFacturado ,  lnIVAExento , lnCP , lnIva ,lnIdEmpOrigen ,lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta
	lcXmlAsiento =""
	*--Seba 10/02/2005
	If This.IsOk
		
*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
		If lnIdEmpresa = 1 ; && Disco
			or lnIdEmpresa = 2 && Jumbo
			lnIdEmpOrigen     = loRs.Fields("IdEmpresa").Value
			lnIdTipoCompDet   = loRs.Fields("idTipoCompDet").Value 
			lnTotalFacturado  = loRsTotalFijo.Fields("totalimpbase").Value
			lnIVAExento       = loRsTotalFijo.Fields("ivaexentoimpbase").Value
			lnCP              = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
			lnIva             = loRsTotalFijo.Fields("ivaimpbase").Value
			lnImpInt          = loRsTotalFijo.Fields("impintimp").Value
			lnCuenta          = loRsMot.Fields("idCuenta").value
			lnSubCuenta       = loRsMot.Fields("idSubCuenta").value
		
			If This.IsOk
				lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen,lnIdbAdm ,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , "S")
			Endif
		Endif
			
	Endif


	*----------------------
	*-- CUENTA CORRIENTE
	*----------------------
	
	*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
	If This.IsOK
		If lnIdEmpresa = 1 ; && Disco
			or lnIdEmpresa = 2 && Jumbo
			This.PrepararCtaCteCli()	
		Endif
	Endif


*-- si corresponde genera mensaje para BizTalk del evento actual
	If This.IsOk And This.AutoGenerarMsgBts
		This.GenerarMsgBtsFromTables(lcXml, "Upsert", "I")
	Endif

	*--------------------
	*--    MANLIBA
	*--------------------
	If This.IsOk And This.UsaManliba
	*-- Prepara para grabar en tablas temporales ...
		This.PrepGuardarMan(betipovalinse)
	*-- Llamo al insertar de detalles en Manliba ...
		If This.IsOk
			This.InsertarTMP()
		Endif
	Endif

*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
*-- se hace depues de la inserrccion en manliba para poder utilizar
*-- PrepGuardarMAN para hacer otras modificaciones !!!
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.Res.ReqFormats     = 'DS.ADO'
		This.Res.ReqFormatsUpda = 'UP.ADO'

	*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
		If lnIdEmpresa = 1 ; && Disco
			or lnIdEmpresa = 2 && Jumbo
			lcXml = This.Res.Save(This.NomEntidad,"CtaCteCliente")
		Else
			lcXml = This.Res.Save(This.NomEntidad,'*')
		Endif
	Endif

*-- invoca al componente transaccional y retorna
	If This.IsOk
		lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlAsiento, lcXmlStock )
	Endif

*-- Devuelvo el IdFact
	If This.IsOk
		lcRet = Alltrim(Str(This.idinterno))
	Endif

*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
	If This.UsaManliba
		This.EliminarTMP()
	Endif

	loRS 			= Null
	loRsArt 		= Null
	loRsFijo 		= Null

	loRsVar 		= Null

	loRsSS 			= Null
	loRsTotalFijo 	= Null

	loRsTotalVar 	= Null

	Return Iif(This.IsOk, lcResult , Null)
Endfunc


*===================================================================
Function ObtenerTipoCC(lnIdb)
*===================================================================
	Local lnIdTipo, loRes

	loRes = This.Global.GetResource()
	This.InvocarOtraAPP( loRes, "MNL", "CC", "LeerxIdb", lnIdb)
	If This.IsOk
		With loRes.GetRS("CC")
			If .RecordCount > 0
				lnIdTipo = .Fields("IdTipo").Value
			Else
				This.Err.setnew( 135, "No se pudo obtener el Tipo del CC" )
			Endif
		Endwith
	Endif
	loRes = Null

	Return Iif(This.IsOk, lnIdTipo, Null)
Endfunc

*===============================================================================================================
Function PrepararMoviStock()
*---------------------------------------------------------------------------------------------------------------	
*-- Modificado x Diego Piña: Especificación sacada de la reunión del día 7/11/2005 con el equipo de logística
*===============================================================================================================
	Local loRS As ADODB.RecordSet
	Local loRsArt As ADODB.RecordSet
	Local lcXmlNMS, lcXmlStock, loRes
	 
	If This.IsOk
		loRes = This.Global.GetResource()
		loRS = This.Res.GetRS("ComprobaTer")
		loRsArt = This.Res.GetRS("ComproTerArti")
	Endif

	If This.IsOk
	* Create Cursor movistock(fecha d,idtipocompdet i,idbi i,idstockd i,idstockh i,Idb i,nrocomprobante i,idmov i,scanning c(20),uxb i,prefijo c(4),Id i,cantidad i,unidades i,motivo c(1),costorep N(15,3)	)
		lcXmlNMS = This.InvocarOtraAPP( "DS.ADO", "SGL", "MoviStock", "Nuevo")
		If This.IsOk
			loRes.ReqFormats = "DS.ADO"
			loRes.DefaultTableType = "C"
			loRes.Load(lcXmlNMS)
			Zap In MoviStock
		Endif
	Endif

	If This.IsOk And (loRS.RecordCount > 0 And loRsArt.RecordCount > 0)
		loRsArt.MoveFirst
		Do While Not loRsArt.Eof
			Select MoviStock
			Append Blank
			Replace fecha 			With	loRS.Fields("FhGeneracion").Value
			Replace idtipocompdet 	With	loRS.Fields("IdTipoCompDet").Value
			Replace idbi 			With	loRS.Fields("Idb").Value
			Replace idstockd 		With	1
			Replace idstockh 		With	0
			Replace Idb 			With	loRS.Fields("Idb").Value			
			Replace idmov 			With	loRS.Fields("IdFact").Value
			Replace prefijo 		With	Int(Val(loRS.Fields("Prefijo").Value))				
			
			*-- Se completa en el t_insertar
			Replace nrocomprobante 	With	0
			
			*-- Siempre va a ser PD, por lo tanto se tiene que completar el scanning y el uxb con lo que viene. 
			*-- Si fuese local se tendría que completar el scanning en blanco y el uxb con 1
			Replace Id 				With	loRsArt.Fields("Id").Value
			Replace scanning 		With	loRsArt.Fields("Scanning").Value && Si es PD, sino ""
			Replace uxb 			With	loRsArt.Fields("Uxb").Value && Si es PD, sino 1
						
			&& Si el artículo es ...
			&& ... pesable, se carga sólo cantidad.
			&& ... ingreso piezas, se carga sólo cantidad (pero sin decimales)
			&& ... ambos, se carga kilos en cantidad, y unidades (sin dec) en unidades.
			Replace cantidad 		With	loRsArt.Fields("Cantidad").Value

			Replace unidades 		With	IIF(loRsArt.fields("Kilos").value = 0, loRsArt.Fields("Cantidad").Value, 0)
			
			Replace motivo 			With	'G'
			
			Replace costorep		With	loRsArt.Fields("costoprecio").Value 
			loRsArt.MoveNext
		Enddo
		loRsArt.MoveFirst
	Endif

	If This.IsOk
		loRes = Createobject('cRes')
		loRes.ReqFormats = 'DS.ADO'
		loRes.AddCursor('MoviStock')
		lcXmlStock = loRes.Save('MoviStock')
	Endif

	If Used("MoviStock")
		Use In MoviStock
	Endif

	loRes 		= Null
	loRS		= Null
	loRsArt		= Null

	Return Iif(This.IsOk, lcXmlStock, Null)
Endfunc





*===================================================================
	Function TraerAtribArticulos(lnIdEmpresa, lnIdRegion)
*===================================================================
	This.InvocarOtraAPP(This.Res, 'MNA', 'ArtiCom', 'TraerAtribArti', lnIdEmpresa, lnIdRegion, This.lcXmlArtiId, "ArtiId")

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function GenerarXmlArtiId()
*===================================================================
	Local loRsArt As ADODB.RecordSet
	Local loRes, lcXml

	If This.IsOk
		loRsArt 	= This.Res.GetRS("ComproTerArti")
	Endif

	If This.IsOk
		Create Cursor ArtiId(Id I)
		Select ArtiId
		If loRsArt.RecordCount > 0
			loRsArt.MoveFirst
			Do While Not loRsArt.Eof
				Append Blank
				Replace Id With loRsArt.Fields("Id").Value
				loRsArt.MoveNext
			Enddo
		Endif
	Endif

	If This.IsOk
		loRes = This.Global.GetResource()
		loRes.ReqFormats = 'TS.ATT'
		loRes.AddCursor("ArtiId", "ArtiId")
		lcXml = loRes.Save()
	Endif

	loRsArt 	= Null
	loRes 		= Null

	Return Iif(This.IsOk, lcXml, Null)
Endfunc

*===================================================================
	Function ObtenerMarcaImportado(lnId)
*===================================================================
	Local lcImportado

	With This.Res.GetRS("ArtiCom")
		.Find('Id='+ Transform(lnId))
		If !.Eof
			lcImportado = .Fields('Importado').Value
		Endif
	Endwith

	Return Iif(This.IsOk, lcImportado, Null)
Endfunc

*===================================================================
	Function ObtenerMarcaComodato(lnId)
*===================================================================
	Local lcComodato

	With This.Res.GetRS("ArtiCom")
		.Find('Id='+ Transform(lnId))
		If !.Eof
			lcComodato = .Fields("Consignacion").Value
		Endif
	Endwith

	Return Iif(This.IsOk, lcComodato, Null)
Endfunc


*===================================================================
	Function TraerImpuestosEmpresa(lnIdEmpresa)
*===================================================================
	This.InvocarOtraAPP(This.Res, 'MNO', 'Empresa', 'LeerImpuestosNAC', lnIdEmpresa)

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function ObtenerMarcaPercepcionIVA()
*===================================================================
	Local lcPercepcion

	With This.Res.GetRS("Empresa")
		.Find('IdImpTipo = 52') && IVA
		If !.Eof
			lcPercepcion = .Fields('Percepcion').Value
		Endif
	Endwith

	Return Iif(This.IsOk, lcPercepcion, Null)
Endfunc

*===================================================================
	Function ObtenerMarcaRetencionIVA()
*===================================================================
	Local lcRetencion

	With This.Res.GetRS("Empresa")
		.Find('IdImpTipo = 52') && IVA
		If !.Eof
			lcRetencion = .Fields('Retencion').Value
		Endif
	Endwith

	Return Iif(This.IsOk, lcRetencion, Null)
Endfunc

*===================================================================
	Function TraerImpArticulos(lcPercepcionIVA, lcRetencionIVA)
*===================================================================
	Local lcTipoImpuesto

	lcTipoImpuesto = lcPercepcionIVA + lcRetencionIVA

	This.InvocarOtraAPP(This.Res, 'MNA', 'ArtiImpuestos', 'TraerImpXXML', 0, This.lcXmlArtiId, "ArtiId", 0, 0, lcTipoImpuesto)

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function ObtenerImpArticulos(lnId, lnImpInt, lnIVAComp, llExento)
*===================================================================
	Local LNAIVACOMP, LNAIMPINT
	
	lnImpInt 	= 0
	lnIVAComp 	= 0
	llExento 	= .F.

	With This.Res.GetRS("ArtiImpuestos")
		.Filter = 'Id=' + Transform(lnId)

		lnaIVAComp = 0
		.Find('idimptipo = 1') && IVACompra
		If !.Eof
			lnaIVAComp = .Fields('Alicuota').Value
		Endif

*-- IVA Venta Consumidor Final
		.Filter = 'Id=' + Transform(lnId) + ' and IdImpTipo = 2 and IdImp=1'
		If .Eof
*-- IVA Venta Otros Conusmidores
			.Filter = 'Id=' + Transform(lnId) + ' and IdImpTipo = 2 and IdImp=2'
		Endif

		If !.Eof
			If .Fields('Alicuota').Value = 0
				llExento = .T.
			Endif
		Endif

		.Filter = 'Id=' + Transform(lnId)
		lnaImpInt = 0
		.Find('idimptipo = 3') && Impuesto Interno
		If !.Eof
			lnaImpInt = .Fields('Alicuota').Value
		Endif

		.Filter = ''
	Endwith

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function CalcularTotalImpBasexArt()
*===================================================================
*!*			Local lnTotalImpBase

*!*			With This.Res.GetRs("Empresa")
*!*				.Find('IdImpTipo = 52') && IVA
*!*				If !.Eof
*!*					lnTotalImpBase = .Fields('Retencion').Value
*!*				EndIf
*!*			EndWith
*!*
*!*			Return Iif(This.IsOk, lnTotalImpBase, Null)
Endfunc


*===================================================================
	Function validar()
*===================================================================
	Local loRS As ADODB.RecordSet
	Local loRsCC As ADODB.RecordSet
	Local loRsArt As ADODB.RecordSet
	Local lnIdb,lnpd,lcxmlidscauxb,lctagxmlidscauxb
	Local lnId,lcScanning,lnUXB,loResVar,lcXml,lcBuscar,lcError

	If This.IsOk
		loRS 	= This.Res.GetRS('ComprobaTer')
		lnIdb 	= loRS.Fields("Idb").Value

		lcError = ""
		This.InvocarOtraAPP( This.Res, "MNL", "CC", "LeerxIdb", lnIdb)
		If This.IsOk
			loRsCC = This.Res.GetRS('CC')
			lnpd   = loRsCC.Fields("Pd").Value

			This.PD 			= lnpd
			lcxmlidscauxb 		= ""
			lctagxmlidscauxb 	= "IdScaUxb"

			loRsArt = This.Res.GetRS('ComproTerArti')
			Create Cursor idscauxb(Id I, scanning c(20),uxb I)

			Do While Not loRsArt.Eof
				lnId		= loRsArt.Fields("Id").Value
				lcScanning	= loRsArt.Fields("Scanning").Value
				lnUXB		= loRsArt.Fields("Uxb").Value
				Insert Into idscauxb(Id,scanning,uxb) Values (lnId,lcScanning,lnUXB)
				loRsArt.MoveNext
			Enddo

			loResVar        			= This.Global.GetResource()
			loResVar.ReqFormats 		= 'TS.ATT'
			loResVar.DefaultTableType 	= 'C'
			loResVar.AddCursor('IdScaUxb')

*-- Asigno el Xml a una Variable para poder seguir el prepararinsertar del Asiento
			lcxmlidscauxb = loResVar.Save()

			Use In idscauxb

			lcXml=This.InvocarOtraAPP( , "SGL", "Stock", "ListarXIdbIdScUxbxXml", lnIdb, lnpd, lcxmlidscauxb, lctagxmlidscauxb)
			If Not This.IsOk
				This.Err.SetFrom( This.Err, This.Err.Value)
			Endif

			Create Cursor articulosstock(Idb I,Id I, scanning c(20), uxb I, cantstock N(15,3) )

			loResVar.DefaultTableType = 'C'
			loResVar.Load(lcXml)

			loRsArt.MoveFirst
			Do While Not loRsArt.Eof
				If lnpd="S"
					lcBuscar= " id = " +Alltrim(Str(loRsArt.Fields("Id").Value))  +" And Scanning='" + Alltrim(loRsArt.Fields("Scanning").Value) + "' And Uxb=" + Alltrim(Str(loRsArt.Fields("Uxb").Value))
				Else
					lcBuscar= " id = " +Alltrim(Str(loRsArt.Fields("Id").Value))
				Endif
				Select articulosstock
				Locate For &lcBuscar
				If Not Found()
					lcError = lcError +  lcBuscar +  " Stock= 0" + Chr(13)
				Else
					If loRsArt.Fields("Cantidad").Value > articulosstock.cantstock
						lcError = lcError +  lcBuscar +  " Stock= "+ Alltrim(Str(articulosstock.cantstock,15,3))+  Chr(13)
					Endif
				Endif
				loRsArt.MoveNext
			Enddo

			If !Empty(lcError)
				This.Err.setnew(120,lcError,,"Validar")
			Endif

			Use In articulosstock

			loResVar= Null
			loRsArt = Null
			loRsCC  = Null
		Else
			This.Err.SetFrom(This.Err, This.Err.Value)
		Endif
	Else
		This.Err.SetFrom( This.Err, This.Err.Value)
	Endif

	loRS			= Null
	lcxmlidscauxb	= Null
	lctagxmlidscauxb= Null
	lcXml			= Null

	Return This.IsOk
Endfunc

*!*		*===================================================================
*!*		*
*!*		*	Métodos t_    (transaccionales)
*!*		*
*!*		*===================================================================
*!*		*!*
*!*		*--
*!*		*!* Function t_insertar( lcxml,lcxmlstock )
*!*		Function t_insertar( lcxml, lcXmlAsiento )
*!*		*!*
*!*			* Inserta la entidad cuyos datos (no updategram) se especifican
*!*			* (uno o más registros)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcret

*!*			lcret = Null

*!*			*-- prepara datos y subentidades
*!*			If This.xmltores( lcxml)
*!*				This.prepararsubent()
*!*			Endif

*!*			*-- revalida
*!*			If This.isok
*!*				This.revalidar( betipovalinse)
*!*			Endif

*!*			*-- realiza la accion
*!*			If This.isok
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.usamanliba
*!*					lcret = This.insertarreal()
*!*					If This.isok
*!*						This.postinsertarreal()
*!*					Endif
*!*				Else
*!*					lcret = This.insertar()
*!*				Endif
*!*			Endif

*!*			*!*
*!*			*--
*!*			*!*	If This.isok
*!*			*!*		This.postinsertar(lcxmlstock )
*!*			*!*	EndIf
*!*			*!*

*!*			Return lcret
*!*		Endfunc

*===================================================================
*///////////////////////////////////////////////////////////////////
*
*	Métodos t_    (transaccionales)
*
*===================================================================
	Function t_insertarintercomp( lcXml)
* Inserta la entidad cuyos datos (no updategram) se especifican
* (uno o más registros)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lcRet


	lcRet = Null
*-- prepara datos y subentidades
	If This.XmlToRes( lcXml)
		This.PrepararSubEnt()
	Endif
*-- revalida
	If This.IsOk
		This.revalidar( betipovalinse)
	Endif

*-- realiza la accion
	If This.IsOk
*-- Según grabe en Manliba, llama a dos métodos diferentes.
		If This.UsaManliba
			lcRet = This.insertarreal()
			If This.IsOk
				This.postinsertarreal()
			Endif
		Else
			lcRet = This.insertar()
		Endif
	Endif
	Return lcRet
Endfunc


*===================================================================
	Function insertar()
*===================================================================
* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
* Inserta la entidad cuyos datos se encuentran en el Res
* (independientemente de su EditMode)
* - Esta implementacion default recorre la lista de subentidades
*   invocando al correspondiente método Insertar de las mismas
* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local losubent, lcRet, loRS, lnIdNro
	

	If This.IsOk
		loRS = This.Res.GetRS('ComprobaTer')

*** Incrementa el nro legal de la factura
		With This.CrearNuevaEnt('ContadorLegal')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				lnidnro= .obtenernro(loRS.Fields("Idb").Value,loRS.Fields("IdTipoCompDet").Value)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			Endif
		Endwith
	Endif

	This.asignaid(lnidnro, "NroFactura",.T.)
	
	*--loRS = Null
	

*!*		Return Iif(This.IsOk, DoDefault(), Null)

		*-- procesa para el objeto actual
		lcRet = This.ProcInsertar()

		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Insertar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		loSubEnt = Null
		Return Iif(This.IsOk, lcRet, NULL)

Endfunc
*===================================================================

*===================================================================
	Function postinsertar(lcXmlStock)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
* Realiza todas las operaciones necesarias
* luego de la grabacion (real) de la recepcion
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lnIdTipoCompDet

*-- Actualiza el Stock
	This.InvocarOtraAPP( , "SGL","MoviStock","Insertar", lcXmlStock, 'MoviStock')

	Return This.IsOk
Endfunc
*===================================================================

*===================================================================
	Function PrepGuardar(tntipoval)
*===================================================================
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
* Se prepar los Datos del SIP (Movimiento de Stock) y de Compras
* para luego cuando se inserta los datos de Recepcion, inmediatamente
* se graba los datos de SIP y Compras
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lcXmlStock

	If DoDefault(tntipoval)
		If This.IsOk
			This.prepararvalorizacion()
		Endif
		If This.IsOk
			lcXmlStock = This.PrepararMoviStock()
		Endif
	Endif

	Return Iif(This.IsOk, lcXmlStock, '')
Endfunc
*===================================================================

*===================================================================
	Function prepararvalorizacion()
*===================================================================
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
* AGREGADO PARA VALORIZACIÓN
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Local lcRet
	Local lcxmlscanuxb, lctagxmlscanuxb, lcxmlidarti, lctagxmlidarti
	Local lcxmlprovidp, lctagxmlprovidp, lcxmlmoneda, lctagxmlmoneda
	Local lovaloriza, loresaux
	Local clocate
	Local loRsArt As ADODB.RecordSet
	Local loRS As ADODB.RecordSet

*-- Creo la Entidad de valorización para recepción del proveedor
	lovaloriza = This.CrearNuevaEnt( "ValorizaFT", This.Res)

*-- Creo una estructura auxiliar para obtener los xml de Artículos
	loresaux = This.Global.GetResource()
*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
	loresaux.DefaultTableType = 'C'
	loresaux.ReqFormats = 'TS.ATT'


*-----------------------------------------------------------------
*!*		Prepara el cursor con los PK de los productos facturados
*-----------------------------------------------------------------
	Create Cursor artiscan(Id I,scanning c(20),uxb I)
	Select artiscan
	loRsArt = This.Res.GetRS("ComproTerArti")
	If This.IsOk
		With loRsArt
			If .RecordCount > 0
				.MoveFirst
				Do While Not loRsArt.Eof
					Append Blank
					Replace Id With 		loRsArt.Fields("Id").Value
					Replace scanning With	loRsArt.Fields("Scanning").Value
					Replace uxb With		loRsArt.Fields("UxB").Value
					.MoveNext
				Enddo
			Endif
		Endwith
	Endif
	loresaux.AddCursor('ArtiScan')
	lcxmlscanuxb = loresaux.Save('ArtiScan')
	lctagxmlscanuxb = "ArtiScan"
*-----------------------------------------------------------------


*-----------------------------------------------------------------
*!*		Prepara el cursor con los id's de los productos facturados
*-----------------------------------------------------------------
	If This.IsOk
		Create Cursor ArtiId(Id I)
		Select ArtiId
		With loRsArt
			If .RecordCount > 0
				.MoveFirst
				Do While Not loRsArt.Eof
					Append Blank
					Replace Id With .Fields("Id").Value
					.MoveNext
				Enddo
			Endif
		Endwith
		loresaux.AddCursor('ArtiId')
		lcxmlidarti = loresaux.Save('ArtiId')
		lctagxmlidarti = "ArtiId"
	Endif
*-----------------------------------------------------------------

	If This.IsOk
*!* Para que los XML's tenga Schema
		loresaux.ReqFormats = 'DS.ADO'

*** Para compatibilidad con valorizacion de SGL
		Create Cursor providp(idp I)
		loRS=This.Res.GetRS("ComprobaTer")
		Select providp
		Append Blank
		Replace idp With loRS.Fields("IdCliente").Value
		loresaux.AddCursor('ProvIdp')
		lcxmlprovidp = loresaux.Save('ProvIdp')
		lctagxmlprovidp = "ProvIdp"
	Endif

	If This.IsOk
		Create Cursor monedas(idmoneda I)
		Select monedas
		Append Blank
		Replace idmoneda With 1
		loresaux.AddCursor('Monedas')
		lcxmlmoneda = loresaux.Save('Monedas')
		lctagxmlmoneda = "Monedas"
	Endif

	If This.IsOk
*-- Invoco al metodo que prepara la valorización fuera de transacción
*-- Function Valorizar(lnIdPais, lnIdEmpresa, lnIdRegion,
*-- lcXmlScanUxb, lcTagXmlScanUxb,
*-- lcXmlIdArti, lcTagXmlIdArti,
*-- llNoCalcula)
		lovaloriza.PreValorizar( This.CodigoPais, loRS.Fields("idempresa").Value, loRS.Fields("idregion").Value, ;
			lcxmlscanuxb, lctagxmlscanuxb, ;
			lcxmlidarti, lctagxmlidarti, ;
			.F., lcxmlprovidp, lcxmlmoneda)
*-- lcxmlprovidp, lctagxmlprovidp, ;
*-- lcxmlmoneda, lctagxmlmoneda, ;
*-- ArtiScan.scanning, ArtiScan.uxb)
		If Not lovaloriza.IsOk
			This.Err.SetFrom(lovaloriza.Err,lovaloriza.Err.Value)
		Endif
	Endif

	lovaloriza		= Null
	loresaux		= Null
	loRsArt			= Null
	loRS			= Null
	lcxmlscanuxb	= Null
	lctagxmlscanuxb	= Null
	lcxmlidarti		= Null
	lctagxmlidarti	= Null
	lcxmlprovidp	= Null
	lctagxmlprovidp	= Null
	lcxmlmoneda		= Null
	lctagxmlmoneda	= Null

	Use In artiscan
	Use In ArtiId
	Use In providp
	Use In monedas

	Return This.IsOk
Endfunc

*!*		*===================================================================
*!*		Function PrepararMoviStock()
*!*			*===================================================================
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			* Prepara los movimiento de Stock para el PostInsertar
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcTipoStock, lcNomEntidad, lcXmlArti, lcResult, lcReqFormats
*!*			Local loRes, loRes2, loRsVal,lnIdb
*!*			Local lcXml, lcXmlStock
*!*			Local loRsArt As ADODB.RecordSet
*!*			Local loRS As ADODB.RecordSet

*!*			*-- Prepara y genera el Registro de Movimiento del Stock
*!*			loRes = This.Global.GetResource()
*!*			If This.IsOk
*!*				*--------------------------------------------------------------------------------
*!*				* Function InvocarOtraApp(lvRes, lcApp,lcClase,lcMethod,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16)
*!*				*--------------------------------------------------------------------------------
*!*				lcXml = This.InvocarOtraAPP( "DS.ADO", "SGL", "MoviStock", "Nuevo")
*!*				If This.IsOk
*!*					loRes.ReqFormats = "DS.ADO"
*!*					loRes.DefaultTableType = "C"
*!*					loRes.Load( lcXml )
*!*					Zap
*!*				Endif
*!*			Endif

*!*			If This.IsOk
*!*				This.Res.ReqFormats = "DS.ADO"
*!*				loRS = This.Res.GetRS( "ComprobaTer" )
*!*				lnIdb= loRS.Fields("Idb").Value
*!*			Endif

*!*			If This.IsOk
*!*				loRsArt = This.Res.GetRS("ComproTerArti")
*!*				If This.IsOk
*!*					If This.IsOk And loRsArt.RecordCount > 0
*!*						loRsArt.movefirst
*!*					Endif
*!*					* Create Cursor movistock(fecha d,idtipocompdet i,idbi i,idstockd i,idstockh i,Idb i,nrocomprobante i,idmov i,scanning c(20),uxb i,prefijo c(4),Id i,cantidad i,unidades i,motivo c(1),costorep N(15,3)	)
*!*				Endif
*!*			Endif

*!*			If This.IsOk
*!*				Do While Not loRsArt.Eof
*!*					Select MoviStock
*!*					Append Blank
*!*					Replace fecha 			With	loRS.Fields("FhGeneracion").Value
*!*					Replace idtipocompdet 	With	loRS.Fields("IdTipoCompDet").Value
*!*					Replace idbi 			With	lnIdb
*!*					Replace idstockd 		With	1
*!*					Replace idstockh 		With	0
*!*					Replace Idb 			With	lnIdb
*!*					Replace nrocomprobante 	With	loRS.Fields("NroFactura").Value
*!*					Replace idmov 			With	loRS.Fields("IdFact").Value
*!*					*VERIFICAR* / Si dejo este If luego pincha el movimiento de stock por PK
*!*					*If This.PD = "S"
*!*						Replace scanning 		With	loRsArt.Fields("Scanning").Value
*!*						Replace uxb 			With	loRsArt.Fields("Uxb").Value
*!*					*Else
*!*					*	Replace scanning 		With	" "
*!*					*	Replace uxb 			With	1
*!*					*EndIf
*!*					*VERIFICAR* / Al Prefijo nosotros lo tenemos String y SGL Int
*!*					Replace prefijo 		With	Int(Val(loRS.Fields("Prefijo").Value))
*!*					Replace Id 				With	loRsArt.Fields("Id").Value
*!*					Replace cantidad 		With	loRsArt.Fields("Cantidad").Value
*!*					Replace unidades 		With	loRsArt.Fields("Cantidad").Value
*!*					Replace motivo 			With	'G'
*!*					Replace costorep		With	0

*!*					loRsArt.movenext
*!*				Enddo
*!*			Endif

*!*			If This.IsOk
*!*				*-- Se genera el XML del Stock para grabarlo posteriormente
*!*				loRes = Createobject('cRes')
*!*				loRes.ReqFormats = 'TS.ATT'
*!*				loRes.AddCursor('MoviStock')
*!*				lcXmlStock = loRes.Save('MoviStock')
*!*				loRes = Null
*!*			Endif
*!*			If Used("MoviStock")
*!*				Use In MoviStock
*!*			Endif

*!*			loRsVal		= Null
*!*			loRes		= Null
*!*			loRsArt		= Null
*!*			loRS		= Null

*!*			Return Iif(This.IsOk, lcXmlStock, '')
*!*		Endfunc

*===================================================================
	Function i_listarxcodi(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCodI",lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
*===================================================================
	Function i_listarxnrolegali(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxNroLegI",lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
*===================================================================
	Function i_listarxfechageni(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxFhGenI",lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc
*===================================================================
*===================================================================
	Function i_listarxccfhgeni(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCCFhGenI",lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_listarxclifhgenI(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxClFhGenI",lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_ListarxCompAsocI(lnidbempresa,lnIdRegion,lnidtipocompDoc,lnIdbDoc,lnnrocomp)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxComAsocI",lnidbempresa,lnIdRegion,lnidtipocompDoc,lnIdbDoc,lnnrocomp)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC
*===================================================================
*===================================================================
	Function i_listarxcod(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCod",lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_listarxnrolegal(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcMueveStock )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxNroLegal",lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcMueveStock )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC

*===================================================================
	Function i_listarxnrolegalviejo(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcCual )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxNroLegalViejo",lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcCual )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_listarxfechagen(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcMueveStock )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxFechaGen",lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcMueveStock )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC

*===================================================================
	Function i_listarxfechagenViejo(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcCual )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxFechaGenViejo",lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcCual )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_listarxccfhgen(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcMueveStock)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCCFhGen",lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcMueveStock )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC
*===================================================================
	Function i_listarxccfhgenViejo(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcCual)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCCFhGenViejo",lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcCual )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc


*===================================================================
	Function i_listarxclientefhgen(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcMueveStock)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCliFhGen",lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcMueveStock )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC
*===================================================================
	Function i_listarxclientefhgenViejo(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcCual)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCliFhGenViejo",lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcCual )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
ENDFUNC


*===================================================================
	Function i_listarxcodviejo(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcCual )
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxCodViejo",lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcCual )
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc





*===================================================================
	Function i_listarxid(lcXml, lcxmltag, lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarxId",lcXml, lcxmltag, lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc




*===================================================================
	Function insertarnulo(lnIdb, lnultnro, lntipocomp, lntipocompdet,lncantidad,lnIdEmpresa, lnIdRegion)
*===================================================================
	Local loRS As ADODB.RecordSet
	Local loRsCC As ADODB.RecordSet
	Local lnidfac , ldfechasvr, lnPrefijo, lok
		
	
	lok = This.Nuevo()  && Devuelve la entidad en blanco (estruc.vacia)
	If lok
		ldfechasvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		This.InvocarOtraAPP( This.Res , "MNL", "CC", "LeerPrefijo", lnIdb)
		If This.IsOk
			loRsCC		= This.Res.GetRS('CC')
			lnPrefijo	= loRsCC.Fields("PrefInterno").Value
		Else
			This.Err.setnew( 121 , 'No se pudo leer el prefijo')
		Endif

		loRS = This.Res.GetRS(This.NomEntidad)
		loRS.Fields("IdtipoComp").Value = lntipocomp
		loRS.Fields("Idb").Value = lnIdb
		loRS.Fields("IdEmpresa").Value  = lnIdEmpresa
		loRS.Fields("IdRegion").Value =  lnIdRegion
		loRS.Fields("IdTipoCompDet").Value = lntipocompdet
		loRS.Fields("IdTipoCompDet").Value = lntipocompdet
		loRS.Fields("FhGeneracion").Value 	= ldfechasvr
		loRS.Fields("IdCliente").Value = 0
		loRS.Fields("IdOrden").Value = 0
		loRS.Fields("IdTipoDoc").Value = 0
		loRS.Fields("Paginas").Value = 0
		loRS.Fields("FhImpContable").Value = ldfechasvr
		loRS.Fields("Estado").Value = 'A'		&&Anulado
		loRS.Fields("Prefijo").Value = lnPrefijo

		For a = 1 To lncantidad		&& Cantidad de numeros a avanzar
			loRS.Fields("IdFact").Value = This.obtenerid(lnIdb, lntipocomp)
			loRS.Fields("NroFactura").Value = lnultnro + a
			This.procinsertar()
			If Not This.IsOk
				Exit
			Endif

		Endfor

	Endif
Endfunc
*===================================================================
	Function obtenerid(lnIdb, lntipocomp)
*===================================================================
	Local lnidnro

	With This.CrearNuevaEnt('contador')
		If Not .IsOk
			This.Err.SetFrom( .Err, .Err.Value)
		Else
*-- Obtiene Nro de FACdContadores
			lnidnro = .obtenernroxidb(lnIdb, lntipocomp)
		Endif
	Endwith

	Return Iif(This.IsOk, Int(lnidnro), 0)
Endfunc
*===================================================================
*===================================================================
	Function insertarreimp()
*===================================================================
	If Not Used("Reimp")
		Create Cursor reimp(IdTipoComp I, Idb I, idfact I, Idtipodocasoc I , Idnrodocasoc I , ts c(24))
	Endif

	With This.Res.GetRS(This.NomTabla)
		If .RecordCount() > 0
			.MoveFirst
			Do While Not .Eof
				Select reimp
				Append Blank
				Replace Idb 		With .Fields("idb").Value
				Replace IdTipoComp 	With .Fields("idtipocomp").Value
				Replace idfact	 	With .Fields("idfact").Value
				Replace Idtipodocasoc	With Iif(Isnull(.Fields("idtipodocasoc").Value),0,.Fields("idtipodocasoc").Value)
				Replace Idnrodocasoc	With Iif(Isnull(.Fields("idnrodocasoc").Value),0,.Fields("idnrodocasoc").Value)
				Replace ts		 	With .Fields("TS").Value
				.MoveNext
			Enddo
			.MoveFirst
		Endif
	Endwith
Endfunc

*===================================================================
	Function generarxmlreimp(lcnombrecursor)
*===================================================================
	Local lcxmlreimp

	With This.Global.GetResource()
		.AddCursor("Reimp", lcnombrecursor)
		.ReqFormats = "TS.ATT"
		lcxmlreimp	= .Save(lcnombrecursor)
	Endwith
	Return Iif(This.IsOk, lcxmlreimp, Null)
Endfunc

*===================================================================
	Function i_reimpresioncomp(lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
*===================================================================
	Local lcXml
	If This.IsOk
		lcXml = This.InvocarT("t_ReimpresionComp", lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
	Endif

	Return Iif(This.IsOk,lcXml,Null)
Endfunc

*===================================================================
	Function t_reimpresioncomp(lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
*===================================================================
	Local loRS As ADODB.RecordSet, lnidnro, ldfechasvr
	Local lorsctacte As ADODB.RecordSet
	Local lorsconcep As ADODB.RecordSet
	Local lorsctacteaux As ADODB.RecordSet
	Local losubent, lcXml, lymontopendiente, lcorigen
	Local lnidbcmov, lnnrofactcmov, lnidtipocompdetcmov, lidtipocomporig, lnmontopendienteorig
	Local lidtipocompcmov, lnidtipocompdetorig, lnnrofactorig, lnIdMovDocOrig
	LOCAL lcTs, lnIdFactcMov, lnidbOrig, lnIdFactorig, loResAux, loCtacte, lcXmlCtaCte
	
	
	

	ldfechasvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
*ldfechasvr = Date()
*-- Lee cabecera
	This.Leer(lnidtipocompent,lnidbent,lnidfactent)

*-- Lee Detalle (Conceptos)
	If This.IsOk
		losubent = This.CrearSubEnt( 'ComproTerConceptos')
		If Not losubent.LeerN( lnidtipocompent,lnidbent,lnidfactent)
			This.Err.SetFrom( losubent.Err)
		Endif
	Endif

	If This.IsOk
		With This.Res.GetRS(This.NomTabla)
			If .RecordCount > 0
				.MoveFirst
				lcts			= .Fields("TS").Value
				lcorigen		= .Fields("Origen").Value
			Endif
		Endwith
	Endif

* -------------------------------------------------------------------------
* 1- Generación de contra-movimiento
*--------------------------------------------------------------------------
	If This.IsOk
		loRS = This.Res.GetRS('ComprobaTer')
		lidtipocomporig			=loRS.Fields("IdTipoComp").Value
		lnmontopendienteorig	= loRS.Fields("MontoPendiente").Value
		lnidbcmov				= loRS.Fields("Idb").Value
		lnidtipocompdetcmov		= loRS.Fields("IdTipoCompDet").Value
		lnnrofactcmov			= loRS.Fields("NroFactura").Value
*			lcTsOrig				= loRs.Fields("TS").Value

*!*	Cambia el valor de IdTipocomp
		Do Case
		Case lnidtipocompent = 5					&& FC
			loRS.Fields("IdTipoComp").Value = 7

		Case lnidtipocompent = 7					&& NC
			loRS.Fields("IdTipoComp").Value = 8

		Case lnidtipocompent = 8					&& ND
			loRS.Fields("IdTipoComp").Value = 7
		Endcase

		lidtipocompcmov = loRS.Fields("IdTipoComp").Value

		With loRS
			.Fields("idTipoDocAsoc").Value = lnidtipocompent
			.Fields("idNroDocAsoc").Value = lnidfactent
			.Fields("FhGeneracion").Value = ldfechasvr
			.Fields("FhImpContable").Value = ldfechasvr
			.Fields("Estado").Value = "E"
			.Fields("MontoPendiente").Value = 0
		Endwith

*!*	Cambia el valor de IdFact
*!*	Preimpresos - Prenumerados
		If lnnrocompcontramov <> 0 And lcnrocompreimp <> 0
			loRS.Fields("IdFact").Value = lnnrocompcontramov
		Else
*!*	Preimpreso sin número, obtiene el nro. legal
			With This.CrearNuevaEnt('ContadorLegal')
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					lnidnro= .obtenernro(loRS.Fields("Idb").Value,loRS.Fields("IdTipoCompDet").Value)
					If Not .IsOk
						This.Err.SetFrom( .Err, .Err.Value)
					Endif
				Endif
			Endwith
			loRS.Fields("IdFact").Value = lnidnro
*				This.AsignaId( lnIdNro, "NroFactura",.T.)
		Endif
		lnidfactcmov = loRS.Fields("IdFact").Value
*!*	Cambia el valor de IdTipocomp, IdFact en el detalle de Conceptos
		lorsconcep = This.Res.GetRS('ComproTerConceptos')
		If lorsconcep.RecordCount > 0
			lorsconcep.MoveFirst
			Do While Not lorsconcep.Eof
				lorsconcep.Fields("IdTipoComp").Value	= loRS.Fields("IdTipoComp").Value
				lorsconcep.Fields("IdFact").Value		= loRS.Fields("IdFact").Value
				lorsconcep.MoveNext
			Enddo
			lorsconcep.MoveFirst
		Endif
*!*	Inserta cabecera
		This.procinsertar()
*!*	Inserta detalle
		If This.IsOk
			losubent.insertar()
			If Not losubent.IsOk
				This.Err.SetFrom( losubent.Err, losubent.Err.Value)
				Exit
			Endif
		Endif

*!*	Inserta el 1er. registro (contra - movimiento) en el cursor a retornar
		This.insertarreimp()

	Endif

* -----------------------------------------------------------------------------------
* 2- Generación de comprobante nuevo (reimpresión del comprobante original)
*------------------------------------------------------------------------------------
*!*	Asigna valores originales
	With loRS
		.Fields("IdTipoComp").Value = lidtipocomporig
		.Fields("idTipoDocAsoc").Value = Null
		.Fields("idNroDocAsoc").Value = Null
		.Fields("MontoPendiente").Value = lnmontopendienteorig
	Endwith
	lnidborig				= loRS.Fields("Idb").Value
	lnidtipocompdetorig		= loRS.Fields("IdTipoCompDet").Value
	lnnrofactorig			= loRS.Fields("NroFactura").Value

*!*	Cambia el valor de IdFact
*!*	Preimpresos - Prenumerados
	If lnnrocompcontramov <> 0 And lcnrocompreimp <> 0
		loRS.Fields("IdFact").Value = lcnrocompreimp
	Else
*!*	Preimpreso sin número, obtiene el nro. legal
		With This.CrearNuevaEnt('ContadorLegal')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				lnidnro= .obtenernro(loRS.Fields("Idb").Value,loRS.Fields("IdTipoCompDet").Value)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			Endif
		Endwith
		loRS.Fields("IdFact").Value = lnidnro
	Endif
	lnidfactorig	= loRS.Fields("IdFact").Value
	lnIdMovDocOrig	= loRS.Fields("IdMovDoc").Value

*!*	Cambia el valor de IdTipocomp, IdFact en el detalle de Conceptos
	If lorsconcep.RecordCount > 0
		lorsconcep.MoveFirst
		Do While Not lorsconcep.Eof
			lorsconcep.Fields("IdTipoComp").Value	= loRS.Fields("IdTipoComp").Value
			lorsconcep.Fields("IdFact").Value		= loRS.Fields("IdFact").Value
			lorsconcep.MoveNext
		Enddo
		lorsconcep.MoveFirst
	Endif

*!*	Inserta cabecera
	This.procinsertar()
*!*	Inserta detalle
	If This.IsOk
		losubent.insertar()
		If Not losubent.IsOk
			This.Err.SetFrom( losubent.Err, losubent.Err.Value)
			Exit
		Endif
	Endif

*!*	Inserta el 2do. registro (reimpresión del original) en el cursor a retornar
	This.insertarreimp()

	lcXml = This.generarxmlreimp("Reimp")

	If Not This.IsOk
		This.Err.SetFrom( This.Err)
	Endif

* -------------------------------------------------------------------------------
* 4- Actualización del comprobante original
* -------------------------------------------------------------------------------
* Actualiza:
* Estado = 'R'
* Doc. asociado = Doc. original reimpreso
* Monto pendiente = 0 para comp. a terceros
*		This.ModificarEstado(lnIdTipoCompent, lnIdbent, lnIdFactent, "R", lcTS)

	If lcorigen = 'T' && Comprob. a terceros
		lymontopendiente = 0
	Else
		lymontopendiente = lnmontopendienteorig
	Endif

&& Se modificó el servicio (lleva un parámetro más) OK
	This.actuacomporig(lnidtipocompent, lnidbent, lnidfactent, lidtipocomporig, lnidfactorig, lnIdMovDocOrig, lymontopendiente, lcts)

* -------------------------------------------------------------------------------------
* 5- Inserción en la Cta. Cte. del proveedor para los comprobantes InterCompany
* -------------------------------------------------------------------------------------
	If lcorigen = 'I'
* Inserta un registro en la Cta. Cte. por el comp. de anulación (contra-movimiento)
		If This.IsOk
* Crea Res auxiliar
			loresaux = This.Global.GetResource()
			loresaux.ReqFormats = 'DS.ADO'

*!*	Crea la entidad CtaCte en el Res auxiliar
			loctacte = This.CrearNuevaEnt( "CtaCte" , loresaux)
			If Not loctacte.IsOk
				This.Err.SetFrom( loctacte.Err, loctacte.Err.Value)
			Endif
			loctacte.i_leerxcomp(lnidtipocompent, lnidbent, lnidfactent)
		Endif

		If This.IsOk
			lorsctacte = loresaux.GetRS('CtaCte')
			lorsctacte.MoveFirst

			lorsctacteaux = Createobject( "ADODB.RecordSet" )
*!* Duplica la estructura del RecordSet de CtaCte.
			For Each lofield In lorsctacte.Fields
				lorsctacteaux.Fields.Append(lofield.Name,lofield.Type,lofield.definedsize)
			Next
			lorsctacteaux.Open()

*!*	Agrega registro de CtaCte para contra - movimiento
*---------------------------------------------------------------------
			lorsctacteaux.AddNew()
*!*	Pasa los datos de CtaCte al RecoreSet auxiliar
			For icount = 0 To ( lorsctacte.Fields.Count - 1 )
				If Not Isnull(lorsctacte.Fields(icount).Value)
					lorsctacteaux.Fields(icount).Value = lorsctacte.Fields(icount).Value
				Endif
			Next

			With lorsctacteaux
				.Fields("Nivel").Value			= lorsctacte.Fields("Nivel").Value + 1
				.Fields("IdTipoCompInt").Value	= lidtipocompcmov
				.Fields("IdbCompInt").Value		= lnidbcmov
				.Fields("IdMovInt").Value		= lnidfactcmov
				.Fields("IdTipoCompExt").Value	= lnidtipocompdetcmov
				.Fields("NroCompExt").Value		= lnnrofactcmov
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhReem").Value		= Null
				Endif
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhCancel").Value	= Null
				Endif
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhAnulacion").Value= Null
				Endif
			Endwith

*!*	Agrega registro de CtaCte para comprobante original
*----------------------------------------------------------------
			lorsctacteaux.AddNew()
			For icount = 0 To ( lorsctacte.Fields.Count - 1 )
				If Not Isnull(lorsctacte.Fields(icount).Value)
					lorsctacteaux.Fields(icount).Value = lorsctacte.Fields(icount).Value
				Endif
			Next

			With lorsctacteaux
				.Fields("Nivel").Value			= lorsctacte.Fields("Nivel").Value
				.Fields("IdTipoCompInt").Value	= lidtipocomporig
				.Fields("IdbCompInt").Value		= lnidborig
				.Fields("IdMovInt").Value		= lnidfactorig
				.Fields("IdTipoCompExt").Value	= lnidtipocompdetorig
				.Fields("NroCompExt").Value		= lnnrofactorig
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhReem").Value		= Null
				Endif
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhCancel").Value	= Null
				Endif
				If !Isnull(.Fields("FhReem").Value)
					.Fields("FhAnulacion").Value= Null
				Endif
			Endwith

			loresaux.Reset()
*!*	Agrega el recordset auxiliar CtaCte a insertar al res
			This.Res.ReqFormats = 'DS.ADO'
			This.Res.addrs(lorsctacteaux, 'CtaCte')
			lcxmlctacte = This.Res.Save('CtaCte')

*!*	Inserta en la Cta. Cte. los 2 registros (contra-movim, original)
			With loctacte
				.i_insertar(lcxmlctacte)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value )
				Endif
			Endwith
		Endif
	Endif

	loRS			= Null
	lorsconcep		= Null
	losubent		= Null
	loresaux		= Null
	lorsctacteaux	= Null
	loctacte        = Null
	

*-- retorna XML
	Return Iif(This.IsOk, lcXml, Null)
Endfunc

*===================================================================
	Function actuacomporig(lnIdTipoComp, lnIdb, lnIdFact, lnidtipocompDoc, lnIdbDoc, lnidmovdoc, lymontopendiente, lcts)
*===================================================================
	If Not This.procejecutar( "ActuaCompOrig", lnIdTipoComp, lnIdb, lnIdFact, lnidtipocompDoc, lnIdbDoc, lnidmovdoc, lymontopendiente, lcts)
		This.Err.setnew( 122, 'No se pudo actualizar el comprobante original')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function modificarestado(lnIdTipoComp,lnIdb,lnIdFact,lcmarca,lcts)
*===================================================================
	If Not This.procejecutar( "ModificarEstado", lnIdTipoComp,lnIdb,lnIdFact,lcmarca,lcts)
		This.Err.setnew( 123, 'No se pudo cambiar el estado del comprobante')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function asignarnumlegal(lnIdTipoComp,lnIdb,lnIdFact,lnnrocomplegal,lcts)
*===================================================================
	Local lnPrefijo
	Local loRsCC As ADODB.RecordSet

	This.InvocarOtraAPP( This.Res , "MNL", "CC", "LeerPrefijo", lnIdb)
	If This.IsOk
		loRsCC		= This.Res.GetRS('CC')
		lnPrefijo	= loRsCC.Fields("PrefInterno").Value
	Else
		This.Err.setnew( 124, 'No se pudo leer el prefijo')
	Endif

	If Not This.procejecutar( "AsignarNumLegal", lnIdTipoComp,lnIdb,lnIdFact,lnnrocomplegal,lnPrefijo,lcts)
		This.Err.SetFrom( This.Err, This.Err.Value)
	Endif

	loRsCC = Null

	Return Iif(This.IsOk, '', Null)
Endfunc


*----------------------------
* LIBRO IVA VENTAS			-
*----------------------------
*===================================================================
	Function i_generarlibroivaventas(ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
*===================================================================
	Local lcXml

	If This.IsOk
* Genera el Xml con el Libro Iva Ventas
		lcXml = This.libroivaventas(ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
	Endif

	This.AutoGenerarMsgBts = .T.
*-- si corresponde genera mensaje para BizTalk del evento actual
	If This.IsOk And This.AutoGenerarMsgBts
		This.GenerarMsgBtsFromTables( lcXml, "GenerarLibroIvaVentas", "I")
	Endif

	If This.IsOk
* Actualiza la fecha de última generación
		This.InvocarT("t_GenerarLibroIvaVentas", lcXml, ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
	Endif

	Return Iif(This.IsOk,'',Null)
Endfunc
*===================================================================
	Function t_generarlibroivaventas(lcXml, ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
*===================================================================
*!*	Es necesario entrar al t_ ya que BizTalk genera el mensaje dentro de la transacción
	Return Iif(This.IsOk,'',Null)
Endfunc

*===================================================================
	Function libroivaventas(ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	If This.Res.ReqFormats <> "DS.ADO"
		This.Res.SetReqFormats( "DS.ADO" )
	Endif
	This.Procleer("LibroIvaVentasX", ldfechadesde, ldfechahasta,lnIdEmpresa,lnIdRegion)
	Return Iif(This.IsOk, This.Res.Save(), Null)
Endfunc

*===================================================================
	Function modiffhivaven(lnidparam,ldfecha,lnIdEmpresa,lnIdRegion, lcts)
*===================================================================
	If Not This.procejecutar( "ModifFhIva", lnidparam,ldfecha,lnIdEmpresa,lnIdRegion, lcts)
		This.Err.setnew( 125, 'No se pudo cambiar la fecha de última generación del Libro Iva Ventas')
	Endif

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_GenerarLibroIvaCompras(ldDesde,ldHasta,lnempresa,lnregion,lnTipo)
*===================================================================
	Local lcXmlRPT, lcXmlCPE, lcXmlRSCuit
	Local lcXml, loRes, lcMes
	Local liPuntero, liTope, liRegistros, lcXmlStruct

	ldDesde = Ttod(ldDesde)
	ldHasta = Ttod(ldHasta)

	This.Res.SetReqFormats('TS.ATT')

*-- Como pincha con "String to long to fit", parceo por fecha y llamo al sp cada 5 dias para q la info
*-- q devulve no sea mucha
	Local ldDesdeAux,ldHastaAux,liSale

*-- Inicializo el Desde y el Hasta en variables aux para controlar el rango solicitado
	ldHastaAux = ldDesde + 4
	ldDesdeAux = ldDesde
	If ldHastaAux > ldHasta
		ldHastaAux = ldHasta
	Endif

*-- Variable de control, .F. sigue, .T. sale
	liSale = .F.
	liRegistros = 0

	Do While !liSale And This.IsOk
		If ldHasta = ldHastaAux
*-- ejecuta el sp, acumula y sale
			liSale = .T.
		Endif

*-- Resource vacio
		If This.IsOk
			This.Res.Reset
		Endif

		If This.IsOk
			lcXmlRPT = This.i_RPTLibroIvaComp(ldDesdeAux,ldHastaAux,lnempresa,lnregion,lnTipo)
		Endif


		If This.IsOk And Not Empty(lcXmlRPT) And Not Isnull(lcXmlRPT)
			This.LoadCursorInterfazIvaCompras(lcXmlRPT)
		Endif

		If This.IsOk And Used("InterfazIvaCompras") then
			If Reccount("InterfazIvaCompras") > 0 then
				liRegistros = liRegistros + Reccount("InterfazIvaCompras")
				lcXmlCPE = This.GenerarXmlCPE()
			Else
				lcXmlCPE = .F.
			Endif
		Else
			lcXmlCPE = .F.
		Endif

*-- Resource vacio
		If This.IsOk
			This.Res.Reset
		Endif

*-- Traigo datos de Cli/Prov/emp
		If This.IsOk And Not Empty(lcXmlCPE) And Not Isnull(lcXmlCPE)
			lcXmlRSCuit = This.i_ListarCPE(lcXmlCPE,"Clientes")

*-- Levanto a cursor Cli/Prov/emp
			If This.IsOk
				lcXmlStruct = "Id I,Tipo c(1),Descrip c(50),Cuit c(20), Responsabilidad I"
				With This.Global.GetResource()
					.settabledef( 0, , ,"Adicional",lcXmlStruct)
					.DefaultTableType = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlRSCuit)
				Endwith
			Endif
		Endif

		If This.IsOk And Reccount("InterfazIvaCompras") > 0
			lcMes = Padl(Month(ldDesde)* 10000 + Year(ldDesde),6,"0")
*-- controlo que tengo los cursores que necesito
			If Used("InterfazIvaCompras") And Used("Adicional")

*-- Agrego al cursor InterfazIvaCompras los campos del adicional y otros necesarios para la interfaz
				Select  lnempresa As idEmpresa, lnregion As idRegion, lcMes As Periodo, I.fhGen,;
					I.descripcomp As tipocomp, I.comprobante, 80 As TipoDoc, a.Cuit , a.Descrip As RazonSocial,;
					I.montog, I.alic, I.iva As montoiva, I.exento As Iva_exen, I.PerIva, I.PerIngBru,;
					I.PerIngBruBA, I.ImpInt, a.Responsabilidad, I.NroCai, I.FhVtoCai, I.Paginas, I.ValorConv ;
					from InterfazIvaCompras I ;
					inner Join Adicional a On a.Id=I.Cliprov And a.Tipo = I.TipoCliProv;
					into Cursor InterfazIvaComprasAux

				Use In Adicional
				Use In LibroIvaCompras
				Use In TotalesIvaCompras
				Use In InterfazIvaCompras

				liPuntero = 1
				liTope = Reccount()

*-- Mando de a 6000 registros
				Do While liTope >= liPuntero And This.IsOk

					Select  * ;
						from InterfazIvaComprasAux ;
						where Recno() >= liPuntero And ;
						Recno() < liPuntero + LIC_MAXREG_MSGBT;
						into Cursor InterfazIvaCompras

*-- Armo el xml que va a viajar a BizTalk
*-- Mantener este nombre de TAG:	InterfazIvaCompras
*-- BizTalk lo tiene por default
					This.Res.Reset
					With This.Global.GetResource()
						.SetReqFormats('DS.ADO')
						.DefaultTableType = 'C'
						.AddCursor('InterfazIvaCompras')
						lcXml = .Save()
					Endwith

					If Used("InterfazIvaCompras")
						Use In InterfazIvaCompras
					Endif

					liPuntero = liPuntero + LIC_MAXREG_MSGBT

					If This.IsOk And Not Empty(lcXml) And Not Isnull(lcXml)
						This.AutoGenerarMsgBts = .T.
*-- si corresponde genera mensaje para BizTalk del evento actual
						If This.IsOk And This.AutoGenerarMsgBts
							This.GenerarMsgBtsFromTables( lcXml, "GenerarLibroIvaCompras", "I")
						Endif

						If This.IsOk
* Actualiza la fecha de última generación
							This.InvocarT("t_GenerarLibroIvaCompras", lcXml)
						Endif
					Else
						This.Err.setnew( 148, 'No se pudo obtener el Xml del Libro IVA Compras' )
					Endif

				Enddo

				If Used("InterfazIvaComprasAux")
					Use In InterfazIvaComprasAux
				Endif

			Else
				This.Err.setnew( 148, 'No se pudo obtener el Xml del Libro IVA Compras' )
			Endif
		Endif

*-- Sumo 5 dias al desde y al hasta
		If This.IsOk
			ldDesdeAux = ldHastaAux + 1
			If ldDesdeAux > ldHasta
				ldDesdeAux = ldHasta - ldDesdeAux
			Endif

			ldHastaAux = ldHastaAux + 5
			If ldHastaAux > ldHasta
				ldHastaAux = ldHasta
			Endif
		Endif
	Enddo
	If This.IsOk And liRegistros = 0 then
		This.Err.setnew( 149, "No se encontraron datos" )
	Endif


	Return Iif(This.IsOk,'',Null)
Endfunc


*===================================================================
	Function t_GenerarLibroIvaCompras(lcXml)
*===================================================================
	Return lcXml
Endfunc

*===================================================================
	Function LoadCursorInterfazIvaCompras(lcXml)
*===================================================================
	Local lcXmlStruct
	myres = This.Global.GetResource()
	myres.settabledef( 0, , ,"LibroIvaCompras", "FhGen d, Pref c(4), Nro c(8), TipoCliProv c(1), CliProv I,"+;
		"MontoG n(15,2), Comis n(15,2), Iva n(15,2), ImpInt n(15,2),PerIva n(15,2), PerIngBru n(15,2),"+;
		"PerIngBruBA n(15,2), Total n(15,2), DescripComp c(50)")
	myres.settabledef( 1, , ,"TotalesIvaCompras", "TipoComp c(70), MontoGravado n(15,2), Comision n(15,2), IVA n(15,2), IvaExento n(15,2), ImpInt n(15,2),"+;
		"Perc_IVA n(15,2), Perc_Ing_Bru n(15,2), Perc_Ing_Bru_BA n(15,2), MontoTotal n(15,2)")
	myres.settabledef( 2, , ,"InterfazIvaCompras", "FhGen d, DescripComp c(3), Comprobante c(12), TipoCliProv c(1), CliProv I,"+;
		"Alic n(5,2), MontoG n(15,2), Exento n(15,2), Iva n(15,2), ImpInt n(15,2),PerIva n(15,2),PerIngBru n(15,2),"+;
		"PerIngBruBA n(15,2), Total n(15,2), NroCai n(18), FhVtoCai d, Paginas I, ValorConv I")
	myres.DefaultTableType = 'C'
	myres.ReqFormats = 'TS.ATT'
	myres.Load(lcXml)
	myres = Null

	Return Iif(This.IsOk,'',Null)
Endfunc

*===================================================================
	Function GenerarXmlCPE()
*===================================================================
	Local lcXml, loRes 

	Select Distinct TipoCliProv As Tipo, Cliprov As Id;
		From InterfazIvaCompras;
		Into Cursor Clientes

	If This.IsOk And Used("Clientes") then
		loRes = This.Global.GetResource()
		loRes.ReqFormats = 'TS.ATT'
		loRes.AddCursor("Clientes", "Clientes")
		lcXml = loRes.Save()
		loRes = Null
	Endif

	If Used("Clientes")
		Use In Clientes
	Endif

	Return Iif(This.IsOk,lcXml,Null)
Endfunc



*!*		*===================================================================
*!*		Function libroivacompras(ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
*!*			*===================================================================
*!*			* Devuelve una lista XML de registros por Documento Raiz
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcXml
*!*			This.Res.DefaultTableType = "C"
*!*			This.Res.setreqformats( "TS.ATT" )
*!*			This.Res.settabledef(0,,"TS.ATT","LibroIvaComprasTer", "Cc I, idTipoCompDet I, NroComp I,"+;
*!*				"FhGeneracion D, RazonSocial c(50), Cuit c(20), CfactSImp N(15,2), ImpInt N(15,2), Total N(15,2),"+;
*!*				"Iva N(15,2), Iva_105 N(15,2), Comision N(15,2), Perc_Iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2),"+;
*!*				"IdEmpresa I, IdRegion I, NroCliProv I")
*!*			This.Res.settabledef(1,,"TS.ATT","LibroIvaComprasEmp", "Cc I, idTipoCompDet I, NroComp I,"+;
*!*				"FhGeneracion D, RazonSocial c(50), Cuit c(20), CfactSImp N(15,2), ImpInt N(15,2), Total N(15,2),"+;
*!*				"Iva N(15,2), Iva_105 N(15,2), Comision N(15,2), Perc_Iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2),"+;
*!*				"IdEmpresa I, IdRegion I, NroCliProv I")
*!*			This.Res.settabledef(2,,"TS.ATT","LibroIvaComprasProv", "Cc I, idTipoCompDet I, NroComp I,"+;
*!*				"FhGeneracion D, RazonSocial c(50), Cuit c(20), CfactSImp N(15,2), ImpInt N(15,2), Total N(15,2),"+;
*!*				"Iva N(15,2), Iva_105 N(15,2), Comision N(15,2), Perc_Iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2),"+;
*!*				"IdEmpresa I, IdRegion I, NroCliProv I")
*!*			This.Res.settabledef(3,,"TS.ATT","LibroIvaComprasTerI", "Cc I, idTipoCompDet I, NroComp I,"+;
*!*				"FhGeneracion D, RazonSocial c(50), Cuit c(20), CfactSImp N(15,2), ImpInt N(15,2), Total N(15,2),"+;
*!*				"Iva N(15,2), Iva_105 N(15,2), Comision N(15,2), Perc_Iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2),"+;
*!*				"IdEmpresa I, IdRegion I, NroCliProv I")

*!*			*!*	Libro Iva Compras NC a Terceros
*!*			If This.proclistar("LibroIvaCompras", ldfechadesde, ldfechahasta,lnIdEmpresa,lnIdRegion)
*!*				*!*	Libro Iva Compras Empresas
*!*				With This.CrearNuevaEnt( "NdNCEmp", This.Res )
*!*					.libroivacompras(ldfechadesde, ldfechahasta,lnIdEmpresa,lnIdRegion)
*!*				Endwith
*!*				If This.IsOk
*!*					*!*	Libro Iva Compras FC/ND del Proveedor
*!*					With This.CrearNuevaEnt( "FacProv", This.Res )
*!*						.libroivacompras(ldfechadesde, ldfechahasta,lnIdEmpresa,lnIdRegion)
*!*					Endwith

*!*					If This.IsOk
*!*						*!*	Libro Iva Compras NC a Terceros INTERCO
*!*						This.proclistar("LibIvaComprasI", ldfechadesde, ldfechahasta,lnIdEmpresa,lnIdRegion)
*!*						If This.IsOk
*!*							lcXml = This.Res.Save()

*!*							* Levanta el XMl a cursor
*!*							This.Res.Load(lcXml)

*!*							Select * From libroivacompraster ;
*!*								union Select * From libroivacomprasemp ;
*!*								union Select * From libroivacomprasprov ;
*!*								union Select * From libroivacomprasterI ;
*!*								into Cursor "LibroIvaCompras"

*!*							Select libroivacompras
*!*							Index On Dtos(fhgeneracion) To  idx_comp
*!*							Set Order To idx_comp
*!*						Endif

*!*						* Libera los cursores de la memoria del RES
*!*						This.Res.Reset()
*!*						* Setea el RES para utilizar RecotdSet ADO
*!*						This.Res.DefaultTableType = "R"
*!*						This.Res.setreqformats( "DS.ADO" )
*!*						* Sube el cursor al RES
*!*						This.Res.AddCursor("LibroIvaCompras")
*!*						lcXml = This.Res.Save()
*!*					Endif
*!*				Endif
*!*			Endif
*!*			Return Iif(This.IsOk, lcXml, Null)
*!*		Endfunc

*===================================================================
	Function modiffhivacomp(lnidparam,ldfecha,lnIdEmpresa,lnIdRegion, lcts)
*===================================================================
	If Not This.procejecutar( "ModifFhIva", lnidparam,ldfecha,lnIdEmpresa,lnIdRegion, lcts)
		This.Err.setnew( 126, 'No se pudo cambiar la fecha de última generación del Libro Iva Compras')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_compararmontos(lnIdTipoComp,lnIdb,lnIdFact)
*===================================================================
	If Not This.procejecutar( "CompararMontos", lnIdTipoComp,lnIdb,lnIdFact)
		This.Err.setnew( 127, 'No se pudieron comparar los montos')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function i_generarinterco(lnIdbAdmEmpOrigen, lnIdbAdmEmpDestino, lnIdTipoComp, lcXmlTransf,lcTagTransf,lcPais,lcAplicacion,llEsTransferencia)
*===================================================================
	Local loRS As ADODB.RecordSet
	Local loRsFijo As ADODB.RecordSet, loRsVar As ADODB.RecordSet
	Local loRsTotalFijo As ADODB.RecordSet, loRsTotalVar As ADODB.RecordSet
	Local loRsSS As ADODB.RecordSet
	Local lnIdEmpresaOrigen, lnIdEmpresaDestino, lnIdRegionOrigen, lnIdRegionDestino, lnIdRegOrigen, lnIdRegDestino
	Local lcCUITEmpresaOrigen, lcCUITEmpresaDestino, lcCUITEmpOrigen, lcCUITEmpDestino
	Local lnPosicion, lnIdEmpOrigen, lnIdEmpDestino
	Local lnIdbEmpOrigen,lnIdMovEmpOrigen,lnIdTipoCompDetEmpOrigen, lnIdbEmpDestino,lnIdMovEmpDestino,lnIdTipoCompDetEmpDestino
	Local lnidcliente, lnIdProv
	Local lcDocumento, lnIdTipoCompDet, lnNroCAI, ldFhVtoCAI, lcEmision, lnPrefijo, lnporcIVA
	Local lnSSant, lnCom, lnIva, lnComSS, lnIVASS, lnComTotal, lnIVATotal
	Local lnComBase, lnIVABase, lnComSSBase, lnIVASSBase, lnComTotalBase, lnIVATotalBase
	Local lnTotalFacturado, lnIVAExento, lnCP, lnIva, lcXmlAsiento
	Local lnIdRegFactOrigen, lnIdRegFactDestino
	Local ldfechasvr
	LOCAL loRsDoc, lnIdOld, lnUxbOld, lnSSold, lcXml, lcResult
 	LOCAL lcScanningOld, lmcPrecioUnitOld


	ldfechasvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

*-- seteo país y aplicación
	If This.IsOk
		This.Pais = lcPais
		This.Aplicacion = lcAplicacion
	Endif

	This.IdTipoComp = lnidTipoComp
	IF lnidTipoComp = TIPOCOMPFACTURAS 				&& 5
		lcDocumento 	= FAC_INTERCO 				&& "FCA"
		lnIdTipoCompDet = TIPOCOMPDET_FAC_INTERCO 	&& 47
	Else											&& 7
		lcDocumento 	= NC_INTERCO 				&& "NAC"
		lnIdTipoCompDet = TIPOCOMPDET_NC_INTERCO 	&& 146
	Endif
	
*-- Hago un nuevo
	If This.IsOk
		This.NuevoCompletoInterco()
	Endif

*-- Busco los IdEmpresa y los IdRegion (Originales!!!)
	If This.IsOk
		This.ObtenerEmpresayRegion(lnIdbAdmEmpOrigen, @lnIdEmpresaOrigen, @lnIdRegionOrigen)
		If This.IsOk
			This.ObtenerEmpresayRegion(lnIdbAdmEmpDestino, @lnIdEmpresaDestino, @lnIdRegionDestino)
		Endif
	Endif

*-- Busco los CUIT (Originales!!!)
	If This.IsOk
		lcCUITEmpresaOrigen = Alltrim(This.ObtenerCUITEmpresa(lnIdEmpresaOrigen))
		If This.IsOk
			lcCUITEmpresaDestino = Alltrim(This.ObtenerCUITEmpresa(lnIdEmpresaDestino))
		Endif
	Endif
*-- Buscar en MNC el IdC correspondiente al CUIT de lnIdEmpresaDestino
	If This.IsOk
		lnidcliente = This.ObtenerIdCliente(lcCUITEmpresaDestino)
		If Not This.IsOk
			This.Err.setnew( 144, "No está cargada la Empresa que recibe el comprobante como Cliente de la que lo emite" )
		Endif
	Endif

*-- Buscar en MNP el IdP correspondiente al CUIT de lnIdEmpresaOrigen
	If This.IsOk
		lnIdProv = This.ObtenerIdProveedor(lcCUITEmpresaOrigen)
		If Not This.IsOk
			This.Err.setnew( 145, "No está cargada la Empresa que emite el comprobante como Proveedora de la que lo recibe" )
		Endif
	Endif

*-- traigo los datos del cliente
	If This.IsOk
		This.TraerDatosCliente(lnidcliente)
		If Used("Clientes") And Reccount("Clientes") = 0 then
			This.Err.setnew( 128, "No se pudieron obtener los datos del Cliente" )
		Endif
	Endif
 
*-- traigo los datos impositivos del idb de la administración
	If This.IsOk
		This.TraerDatosImp(lnIdbAdmEmpOrigen)
		If This.IsOk
			If Used("DatosImp") And Reccount("DatosImp") > 0 then
				Select * From DatosImp Where IdTipoComp = This.IdTipoComp And idtipocompdet = lnIdTipoCompDet Into Cursor DatosImp Readwrite
				If Reccount("DatosImp") = 0 then
					This.Err.setnew( 129, "No se pudieron obtener los datos impositivos del CC" )
				Endif
			Else
				This.Err.setnew( 130, "No se pudieron obtener los datos impositivos del CC" )
			Endif
		Endif
	Endif

*-- Obtener el NroCAI y la Fecha de Vto del CAI.
	If This.IsOk
		This.TraerDatosCAI(lnIdbAdmEmpOrigen, This.IdTipoComp, lnIdTipoCompDet, ldfechasvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
	Endif

*-- obtengo prefijo
	If This.IsOk
		lnPrefijo = This.ObtenerPrefijoLegal(lnIdEmpresaOrigen, lnIdTipoCompDet, lnIdbAdmEmpOrigen)
	Endif

*-- Cargo la cabecera
	If This.IsOk
		loRS = This.Res.GetRS(This.NomTabla)
		If This.IsOk
			loRS.Fields("IdTipoComp").Value 		= This.IdTipoComp
			loRS.Fields("Idb").Value 		    	= lnIdbAdmEmpOrigen
			loRS.Fields("IdFact").Value 			= 0
			loRS.Fields("IdEmpresa").Value 			= lnIdEmpresaOrigen
			loRS.Fields("IdRegion").Value 			= lnIdRegionOrigen
			loRS.Fields("IdTipoCompDet").Value 		= lnIdTipoCompDet
			loRS.Fields("NroFactura").Value 		= 0
			loRS.Fields("FhGeneracion").Value 		= ldfechasvr
			loRS.Fields("Responsable").Value 		= This.Global.usuario
			loRS.Fields("IdCliente").Value 			= lnidcliente
			loRS.Fields("Nombre").Value 			= Clientes.Nombre
			loRS.Fields("Calle").Value 				= Clientes.Calle
			loRS.Fields("Nro").Value 				= Clientes.Nro
			loRS.Fields("Piso").Value 				= Clientes.Piso
			loRS.Fields("Dto").Value 				= Clientes.Oficina
			loRS.Fields("IdOrden").Value 			= Clientes.IdOrden
			loRS.Fields("IdTipoDoc").Value 			= Clientes.IdTipoDoc
			loRS.Fields("NroDocumento").Value 		= Clientes.NroDocumento
			loRS.Fields("TipoResponsable").Value 	= RESPONSABLE_INSCRIPTO
			loRS.Fields("FhIniActEmp").Value 		= DatosImp.FhInicioActividades
*!* 30/08/2002 Modificación de Fecha de Imputación Contable
*!* 27/09/2002 Modificación de Fecha de Imputación Contable ContraOrden
** loRS.Fields("FhImpContable").Value 		= ldfechasvr
*!* Fin 27/09/2002
*!* Fin 30/08/2002
			loRS.Fields("IngBrutosEmp").Value 		= DatosImp.IIBB
			loRS.Fields("ImpInternosEmp").Value 	= DatosImp.IIII
			loRS.Fields("FhVtoCaiEmp").Value 		= ldFhVtoCAI
			loRS.Fields("NroCaiEmp").Value 			= lnNroCAI
			loRS.Fields("Emision").Value 			= lcEmision
			loRS.Fields("Paginas").Value 			= 0
			loRS.Fields("Estado").Value 			= ESTADO_FACTER_PENDIENTE
			loRS.Fields("Prefijo").Value 			= lnPrefijo
			loRS.Fields("Origen").Value 			= "I"
		Endif
	Endif

*-- traigo la valorización por fac
	*--Sebas 21/10/2005
	If This.IsOk 
		If llEsTransferencia then
			This.InvocarOtraAPP( This.Res, "SGL", "Transfer", "TraerValorizacionxFac", lcXmlTransf,lcTagTransf, lnIdEmpresaOrigen, lnIdRegionOrigen)
		Else
			This.InvocarOtraAPP( This.Res, "SGL", "RecTransferencia", "TraerValorizacionxFac", lcXmlTransf,lcTagTransf, lnIdEmpresaOrigen, lnIdRegionOrigen)
		Endif
	Endif
	
*-- preparo subentidades
	If This.IsOk
		This.PrepararSubEnt()
	Endif

	If This.IsOk
*-- Recuperar las comisiones IC a aplicar para cada sector/sección
*-- MNO.Empresa.Traer_ComisionesIC(IdEmpresaOrigen,IdEmpresaDestino)
		This.TraerComisionesIC(lnIdEmpresaOrigen, lnIdEmpresaDestino)
		If Used("Comision") And Reccount("Comision") = 0 then
			This.Err.setnew( 131, "No se pudieron obtener las Comisiones" )
		Endif
	Endif

*-- obtengo el IVA
	If This.IsOk
		lnporcIVA = This.ObtenerIva()
	Endif

*-- Para cada artículo incluido en la transferencia, asociarle
*-- la comisión correspondiente
	If This.IsOk
		If This.Res.IsTable("ComproTERArtiFijo")
			loRsFijo = This.Res.GetRS("ComproTERArtiFijo")
			loRsFijo.Sort = "id,scanning,uxb,ss,cpreciounit"
		Endif

		If This.IsOk
			If This.Res.IsTable("ComproTERArtiVar")
				loRsVar = This.Res.GetRS("ComproTERArtiVar")
				loRsVar.Sort = "id,scanning,uxb,ss,cpreciounit"
			Endif
		Endif

		If This.IsOk
			If This.Res.IsTable("ComproTERTotalFijo")
				loRsTotalFijo = This.Res.GetRS("ComproTERTotalFijo")
			Endif
		Endif

		If This.IsOk
			If This.Res.IsTable("ComproTERTotalVar")
				loRsTotalVar = This.Res.GetRS("ComproTERTotalVar")
			Endif
		Endif

		If This.IsOk
			If This.Res.IsTable("ComproTerTotalSS")
				loRsSS = This.Res.GetRS("ComproTerTotalSS")
			Endif
		Endif

		If This.IsOk
			If This.Res.IsTable("ComproTerDoc")
				loRsDoc = This.Res.GetRS("ComproTERDoc")
			Endif
		Endif

* aplico el idint del fijo a los conceptos variables relacionados
		If This.IsOk
			If 	loRsFijo.RecordCount > 0 AND loRsVar.RecordCount > 0
				loRsFijo.MoveFirst
				Do While (Not loRsFijo.Eof)
					lnIdOld 		= loRsFijo.Fields("id").Value
					lcScanningOld	= loRsFijo.Fields("Scanning").Value
					lnUxBOld		= loRsFijo.Fields("UxB").Value
					lnSSOld			= loRsFijo.Fields("ss").Value
					lmCPrecioUnitOld = loRsFijo.Fields("cpreciounit").Value
					
*					loRsVar.Find("id = "+ Alltrim(Str(lnIdOld))+ " and "+ ;
*								 "scanning = '" + Alltrim(lcScanningOld))+ "' and uxb = "+ Alltrim(Str(lnUxBOld))+" and ss = "+Alltrim(Str(lnSSOld))+" and cpreciounit ="+ALLTRIM(STR(lmCPrecioUnitOld,10,2)))
					Do While NOT loRsVar.Eof ;
						And loRsVar.Fields("id").value = lnIdOld ;
						and loRsVar.Fields("scanning").value = Alltrim(lcScanningOld) ;
						and loRsVar.Fields("uxb").value = lnUxBOld ;
						and loRsVar.Fields("ss").value = lnSSOld ;
						and loRsVar.Fields("cpreciounit").value = lmCPrecioUnitOld

						loRsVar.Fields("IdInt").Value 			= loRsFijo.Fields("IdInt").Value
						loRsVar.MoveNext
					Enddo
					loRsFijo.MoveNext
				Enddo
			Endif
		Endif
		
		
		loRsFijo.Sort = "SS ASC"
		
		If This.IsOk
			If 	loRsFijo.RecordCount > 0
				lnComTotalBase = 0
				lnComTotal 	   = 0
				lnIVATotalBase = 0
				lnIVATotal     = 0
				loRsFijo.MoveFirst
				Do While (Not loRsFijo.Eof)
					lnComSSBase = 0
					lnComSS 	= 0
					lnIVASSBase = 0
					lnIVASS 	= 0
					lnSSant   	= loRsFijo.Fields("SS").Value
					If Seek(Str(lnSSant,2),"Comision") then
						Do While (Not loRsFijo.Eof) And (loRsFijo.Fields("SS").Value = lnSSant)
							lnComBase 	= 0
							lnCom 	  	= 0
							lnIVABase 	= 0
							lnIva	  	= 0
							lnComBase 	= Round(loRsFijo.Fields("cfactsimpimpbase").Value * (Comision.ComisVenta / 100), REDONDEO_TOTAL)
							lnCom 	  	= Round(loRsFijo.Fields("cfactsimpimp").Value * (Comision.ComisVenta / 100), REDONDEO_TOTAL)
							lnComSSBase = lnComSSBase + lnComBase
							lnComSS   	= lnComSS + lnCom
							lnIVABase 	= Round(lnComBase * (lnporcIVA / 100), REDONDEO_TOTAL)
							lnIva 	  	= Round(lnCom * (lnporcIVA / 100), REDONDEO_TOTAL)
							lnIVASSBase = lnIVASSBase + lnIVABase
							lnIVASS   	= lnIVASS + lnIva
							loRsFijo.Fields("ivaimpbase").Value	= loRsFijo.Fields("ivaimpbase").Value + lnIVABase
							loRsFijo.Fields("ivaimp").Value		= loRsFijo.Fields("ivaimp").Value + lnIva
							If This.IsOk
								loRsVar.AddNew
								loRsVar.Fields("Id").Value 			= loRsFijo.Fields("Id").Value
								loRsVar.Fields("IdInt").Value 		= loRsFijo.Fields("IdInt").Value
								loRsVar.Fields("Scanning").Value 	= loRsFijo.Fields("Scanning").Value
								loRsVar.Fields("UxB").Value 		= loRsFijo.Fields("UxB").Value
								loRsVar.Fields("IdConcepto").Value 	= CONCEPTO_COMISION
								loRsVar.Fields("ImporteBase").Value = lnComBase
								loRsVar.Fields("Importe").Value 	= lnCom
							Endif
							loRsFijo.MoveNext
						Enddo
						lnComTotalBase = lnComTotalBase + lnComSSBase
						lnComTotal 	   = lnComTotal + lnComSS
						lnIVATotalBase = lnIVATotalBase + lnIVASSBase
						lnIVATotal 	   = lnIVATotal + lnIVASS
						If This.IsOk
							loRsSS.AddNew
							loRsSS.Fields("SS").Value 			= lnSSant
							loRsSS.Fields("ImporteBase").Value 	= lnComSSBase
							loRsSS.Fields("Importe").Value 		= lnComSS
						Endif
					Else
						This.Err.setnew( 132, "No está cargada la comisión para el SS" )
						Exit
					Endif
				Enddo
				If This.IsOk
					loRsTotalFijo.Fields("ivaimpbase").Value = loRsTotalFijo.Fields("ivaimpbase").Value + lnIVATotalBase
					loRsTotalFijo.Fields("ivaimp").Value 	 = loRsTotalFijo.Fields("ivaimp").Value + lnIVATotal
*- sumo al total de la factura
					loRsTotalFijo.Fields("totalimpbase").Value = loRsTotalFijo.Fields("CFactSimpimpbase").Value + loRsTotalFijo.Fields("ImpIntimpbase").Value  + loRsTotalFijo.Fields("IVAimpbase").Value + lnComTotalBase
					loRsTotalFijo.Fields("totalimp").Value 	   = loRsTotalFijo.Fields("CFactSimpimp").Value + loRsTotalFijo.Fields("ImpIntimp").Value  + loRsTotalFijo.Fields("IVAimp").Value + lnComTotal
*- fin sumo al total de la factura
				Endif
				If This.IsOk
					loRsTotalVar.AddNew
					loRsTotalVar.Fields("IdConcepto").Value 	= CONCEPTO_COMISION
					loRsTotalVar.Fields("ImporteBase").Value	= lnComTotalBase
					loRsTotalVar.Fields("Importe").Value 		= lnComTotal
				Endif
			Else
				This.Err.setnew( 133, "No se pudieron obtener los datos de la transferencia" )
			Endif
		ENDIF
*- Carga la referencia de transferencias asociadas
		IF This.isok
			This.LlenarRsDoc(loRsDoc,llEsTransferencia,lcXmlTransf)
		endif	
	Endif

*-- Valores para la OP de IC
	If This.IsOk
		loRS.Fields("MontoPendiente").Value 	= loRsTotalFijo.Fields("totalimpbase").Value
		loRS.Fields("MontoOriginal").Value 		= loRsTotalFijo.Fields("totalimpbase").Value
	Endif

*-- obtengo y reemplazo el idinterno
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.ObtieneyReemplazaIdInterno()
	Endif

*-- genero el sursor de impuestos
	If This.IsOk
		This.GenerarCursorImpuestos(This.Pais)
	Endif

*-- genero el Xml del asiento
	If This.IsOk
		lnTotalFacturado = loRsTotalFijo.Fields("totalimpbase").Value
		lnIVAExento = loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnCP = loRsTotalFijo.Fields("cfactsimpimpbase").Value + loRsTotalFijo.Fields("ImpIntimpbase").Value + loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnIva = loRsTotalFijo.Fields("ivaimpbase").Value
		If This.IsOk
			lcXmlAsiento = This.GenerarXMLAsiento(lnIdEmpresaOrigen,lnIdEmpresaDestino,lnIdbAdmEmpOrigen,lnIdbAdmEmpDestino,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva,lnComTotalBase)
		Endif
	Endif

*-- si corresponde genera mensaje para BizTalk del evento actual
	If This.IsOk And This.AutoGenerarMsgBts
		This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
	Endif

*-- Solo si esta grabando en tablas temporales ...
	If This.IsOk And This.UsaManliba
*-- Prepara para grabar en tablas temporales ...
		This.PrepGuardarMan(betipovalinse)
*-- Llamo al insertar de detalles en Manliba ...
		If This.IsOk
			This.InsertarTMP()
		Endif
	Endif

*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
*-- se hace depues de la inserrccion en manliba para poder utilizar
*-- PrepGuardarMAN para hacer otras modificaciones !!!
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.Res.ReqFormats     = 'DS.ADO'
		This.Res.ReqFormatsUpda = 'UP.ADO'
		lcXml = This.Res.Save(This.NomEntidad)
	Endif

*-- invoca al componente transaccional y retorna
	If This.IsOk
* This.Llamar_a_Facturacion_a_Terceros(lnidb, lnidmov)
*-- Generar una factura a terceros, para el cliente determinado,
*-- fecha del día, artículos, cantidades, precio de venta (CP) y
*-- comisión sin controlar ni actualizar stock
* lcresult = This.invocart("t_Insertar", lcxml, "I", lcXmlAsiento)
* lcresult = This.invocart("t_Insertar", lcxml, lcXmlAsiento)
		lcResult = This.InvocarT("t_generarinterco", lcXml, lcXmlTransf, lcTagTransf, "S", lcXmlAsiento, llEsTransferencia)
	Endif

*-- Elimina las tablas de Manliba .... para no dejar basura aunqie traiga error
	If This.UsaManliba
		This.EliminarTMP()
	Endif

*-- elimino el cursor clientes
	If Used("Clientes")
		Use In Clientes
	Endif

*-- elimino el cursor de datos impositivos
	If Used("DatosImp")
		Use In DatosImp
	Endif

*-- elimino el cursor comision
	If Used("Comision")
		Use In Comision
	Endif

*-- Elimino el cursor de cabecera de asientoa
	If Used("AscAsientos")
		Use In AscAsientos
	Endif

*-- Elimino el cursor de detalle de asientoa
	If Used("AscAsientosDet")
		Use In AscAsientosDet
	Endif

	loRS 			= Null
	loRsFijo 		= Null
	loRsVar 		= Null
	loRsTotalFijo 	= Null
	loRsTotalVar 	= Null
	loRsSS 			= Null
	loRsDoc         = Null
	

	Return Iif(This.IsOk, lcResult, Null)
Endfunc

*===================================================================
	Function t_generarinterco(lcXml, tcXMLMov, tcTAGMov, lcFacturado, lcXmlAsiento, llEsTransferencia)
*===================================================================

*-- actualizo en RECTransferencia
	If This.IsOk
		If Not llEsTransferencia
			This.InvocarOtraAPP( , "SGL", "RecTransferencia", "ActualizarXML", tcXMLMov, tcTAGMov, lcFacturado)
		Else
			This.InvocarOtraAPP( , "SGL", "Transfer", "Actualizar", tcXMLMov, tcTAGMov, lcFacturado)
		Endif
	Endif

*-- genero una factura a terceros y el asiento
	If This.IsOk
		This.t_Insertar(lcXml, lcXmlAsiento)
	Endif

	Return Iif(This.IsOk,'',Null)
Endfunc

*===================================================================
	Function LlenarRsDoc(loRsDoc,llEsTransferencia,lcXml)
*===================================================================
	LOCAL myres
	myres = This.Global.GetResource()
	myres.DefaultTableType = "C"
	myres.SetTableDef(0, , ,"Transferencias", "Idb I, IdMov I, Ts C(24)")
	myres.Load(lcXml) 
	myres = null 

	If Used('Transferencias')
		Select Transferencias
		Go top
		scan
			loRsDoc.AddNew
			If llEsTransferencia then
				loRSDoc.Fields("IdTipoCompDoc").Value	= TIPOCOMP_TRANSFERENCIA
			Else
				loRSDoc.Fields("IdTipoCompDoc").Value	= TIPOCOMP_RECTRANSF
			Endif
			loRsDoc.Fields("IdbDoc").Value 				= Transferencias.Idb
			loRsDoc.Fields("IdMovDoc").Value			= Transferencias.IdMov
		EndScan
		USE IN Transferencias
	ENDIF
				
Endfunc
*===================================================================
	Function GenerarXMLAsiento(lnIdEmpOrigen,lnIdEmpDestino,lnIdbAdmEmpOrigen,lnIdbAdmEmpDestino,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva,lnComTotal)
*===================================================================
	Local loRsVar 	As ADODB.RecordSet
	Local lnIdConcepto, lnImpuestos, lcCuentaContable
	Local lnIdbAdmHolding
	Local loRes, lcXml

*!* 30/08/2002 Modificación de Fecha de Imputación Contable
*!* 27/09/2002 Modificación de Fecha de Imputación Contable
*!*			   ContraOrden, vuelve como antes.
	Local ldFhImpContable
	Local loRS 	As ADODB.RecordSet

	If This.IsOk
		loRS 	= This.Res.GetRS(This.NomTabla)
	Endif

	If This.IsOk
		ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdmEmpOrigen)
	Endif

	If This.IsOk
		loRS.Fields("FhImpContable").Value	= ldFhImpContable
	Endif
*!* Fin 30/08/2002
*!* Fin 27/09/2002

*-- obtengo RsVar para las cuentas de percepciones
	If This.IsOk
		If This.Res.IsTable("ComproTERArtiVar")
			loRsVar = This.Res.GetRS("ComproTERArtiVar")
		Endif
	Endif

*-- Asientos Contables
	If This.IsOk
		With This.CrearNuevaEnt("ASCAsiento")
			If Not Used("ASCAsientos")
				.AsientoVacio()
			Endif
*-- Asiento del Origen de la Transferencia
*-- Cabecera
			If This.IsOk
				This.AscCab(1, lnIdbAdmEmpOrigen, lnIdTipoCompDet, lnIdEmpOrigen, ldFhImpContable)
			Endif
*-- Detalle
*--- Clientes Interco
			If This.IsOk
*This.AscDet(1, lnIdbAdmEmpOrigen, "INTERCOMPANY", "D", lnTotalFacturado, , , lnIdEmpDestino)
				This.AscDet(1, lnIdbAdmEmpOrigen, "INTERCOMPANY", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "D", "H"), lnTotalFacturado, , , lnIdEmpDestino)
			Endif
*--- IVA CF
			If This.IsOk
*This.AscDet(1, lnIdbAdmEmpOrigen, "IVA COMPRAS", "D", lnIVAExento)
				This.AscDet(1, lnIdbAdmEmpOrigen, "IVA COMPRAS", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "D", "H"), lnIVAExento)
			Endif
*--- Clientes Interco
			If This.IsOk
*This.AscDet(1, lnIdbAdmEmpOrigen, "INTERCOMPANY", "H", lnCP, , , lnIdEmpDestino)
				This.AscDet(1, lnIdbAdmEmpOrigen, "INTERCOMPANY", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "H", "D"), lnCP, , , lnIdEmpDestino)
			Endif
*--- IVA Débito Fiscal
			If This.IsOk
*This.AscDet(1, lnIdbAdmEmpOrigen, "IVA VENTAS", "H", lnIVA)
				This.AscDet(1, lnIdbAdmEmpOrigen, "IVA VENTAS", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "H", "D"), lnIva)
			Endif
*Por el momento no se calculan percepciones para Interco
*!*						*--- Percepciones
*!*						If This.IsOK and loRsVar.RecordCount > 0 then
*!*							loRsVar.MoveFirst
*!*							DO while Not loRsVar.EOF
*!*								lnIdConcepto = loRsVar.Fields("IdConcepto").Value
*!*								If lnIdConcepto <> CONCEPTO_COMISION
*!*									If This.Es_Impuesto(lnIdConcepto)
*!*										lcCuentaContable = Alltrim(Impuestos.CuentaContable)
*!*										If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then
*!*											This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" )
*!*											Exit
*!*										Else
*!*											lnImpuestos =  loRsVar.Fields("ImporteBase").Value
*!*											This.AscDet(1, lnIdbAdmEmpOrigen, lcCuentaContable, "H", lnImpuestos)
*!*										EndIf
*!*									EndIf
*!*								EndIf
*!*								loRsVar.MoveNext
*!*							EndDo
*!*						EndIf
*--- Comisiones Ganadas
*-- CC: SI Disco = AdmHolding SINO AdmCCOrigen

			If This.IsOk
				*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
				If lnIdEmpOrigen = EMPRESA_DISCO Or lnIdEmpOrigen = EMPRESA_JUMBO then
					If This.IsOk
						lnIdbAdmHolding = This.ObtenerAdminReg(lnIdEmpOrigen, 0)
						If Not This.IsOk
							This.Err.setnew( 146, "No se puede obtener el CC de la Administración Holding" )
						Endif
					Endif
				Else
					lnIdbAdmHolding = lnIdbAdmEmpOrigen
				Endif
			Endif
			If This.IsOk
*This.AscDet(1, lnIdbAdmHolding, "COMISION INTERCO", "H", lnComTotal, , , 1, lnIdEmpDestino)
				This.AscDet(1, lnIdbAdmHolding, "COMISION INTERCO", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "H", "D"), lnComTotal, , , Iif(This.IdTipoComp = TIPOCOMPFACTURAS, 1, 0), lnIdEmpDestino)
			Endif
*-- Fin Asiento del Origen de la Transferencia
*-- Asiento del Destino de la Transferencia
*-- Cabecera
			If This.IsOk
				This.AscCab(2, lnIdbAdmEmpDestino, lnIdTipoCompDet, lnIdEmpDestino, ldFhImpContable)
*-- Detalle
*--- Proveedores Interco
				If This.IsOk
*This.AscDet(2, lnIdbAdmEmpDestino, "INTERCOMPANY", "H", lnTotalFacturado, , , lnIdEmpOrigen)
					This.AscDet(2, lnIdbAdmEmpDestino, "INTERCOMPANY", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "H", "D"), lnTotalFacturado, , , lnIdEmpOrigen)
				Endif
*--- IVA Débito Fiscal
				If This.IsOk
*This.AscDet(2, lnIdbAdmEmpDestino, "IVA COMPRAS", "H", lnIVAExento)
					This.AscDet(2, lnIdbAdmEmpDestino, "IVA COMPRAS", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "H", "D"), lnIVAExento)
				Endif
*--- Proveedores Interco
				If This.IsOk
*This.AscDet(2, lnIdbAdmEmpDestino, "INTERCOMPANY", "D", lnCP, , , lnIdEmpOrigen)
					This.AscDet(2, lnIdbAdmEmpDestino, "INTERCOMPANY", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "D", "H"), lnCP, , , lnIdEmpOrigen)
				Endif
*--- IVA Crédito Fiscal
				If This.IsOk
*This.AscDet(2, lnIdbAdmEmpDestino, "IVA COMPRAS", "D", lnIVA)
					This.AscDet(2, lnIdbAdmEmpDestino, "IVA COMPRAS", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "D", "H"), lnIva)
				Endif
*--- Percepciones
*!*							If This.IsOK and loRsVar.RecordCount > 0 then
*!*								loRsVar.MoveFirst
*!*								DO while Not loRsVar.EOF
*!*									lnIdConcepto = loRsVar.Fields("IdConcepto").Value
*!*									If lnIdConcepto <> CONCEPTO_COMISION
*!*										If This.Es_Impuesto(lnIdConcepto)
*!*											lcCuentaContable = Alltrim(Impuestos.CuentaContable)
*!*											If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then
*!*												This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" )
*!*												Exit
*!*											Else
*!*												lnImpuestos =  loRsVar.Fields("ImporteBase").Value
*!*												This.AscDet(2, lnIdbAdmEmpDestino, lcCuentaContable, "D", lnImpuestos)
*!*											EndIf
*!*										EndIf
*!*									EndIf
*!*									loRsVar.MoveNext
*!*								EndDo
*!*							EndIf
*--- Comisiones Ganadas
*-- CC: SI Disco = AdmHolding SINO AdmCCOrigen
				If This.IsOk
				*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
					If lnIdEmpDestino = EMPRESA_DISCO Or lnIdEmpDestino = EMPRESA_JUMBO then
						If This.IsOk
							lnIdbAdmHolding = This.ObtenerAdminReg(lnIdEmpDestino, 0)
							If Not This.IsOk
								This.Err.setnew( 146, "No se puede obtener el CC de la Administración Holding" )
							Endif
						Endif
					Else
						lnIdbAdmHolding = lnIdbAdmEmpDestino
					Endif
				Endif
				If This.IsOk
*This.AscDet(2, lnIdbAdmHolding, "COMISION INTERCO", "D", lnComTotal, , , 0, lnIdEmpOrigen)
					This.AscDet(2, lnIdbAdmHolding, "COMISION INTERCO", Iif(This.IdTipoComp = TIPOCOMPFACTURAS, "D", "H"), lnComTotal, , , Iif(This.IdTipoComp = TIPOCOMPFACTURAS, 0, 1), lnIdEmpOrigen)
				Endif
			Endif
*-- Fin Asiento del Destino de la Transferencia
			If This.IsOk
				loRes = This.Global.GetResource()
				loRes.AddCursor ("ASCAsientos", "ASCAsientos")
				loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
				lcXml = loRes.Save()
				Use In AscAsientos
				Use In AscAsientosDet
				lcXml = .PrepararInsertar(lcXml, .T.)
				If .Err.Value <> 0
					This.Err.setnew( , .Err.Msg)
				Endif
			Endif
		Endwith
	Endif
*-- Fin Asientos Contables
	loRsVar = Null
	loRes 	= Null
	loRS 	= Null

	Return Iif(This.IsOk,lcXml,Null)
Endfunc


*===================================================================
* Function t_Insertar(lcXml, lcXmlAsiento)
	Function t_Insertar(lcXml, lcXmlAsiento, lcXmlStock,lcXmlCtaCte)
*===================================================================
* Inserta la entidad cuyos datos (no updategram) se especifican
* (uno o más registros)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
	Local lcXmlStockN
	Local lcRet
	LOCAL lcRetorno 


	lcRet = Null

	
	ForzarSubEnt = "ComproTerTotal, ComproTerDoc, ComproTerMotivo , Comprotertotalcont"

	If This.XmlToRes(lcXml)
		This.PrepararSubEnt()
	Endif

	If This.IsOk
		This.revalidar(betipovalinse)
	Endif




	If This.IsOk
		With This.Res.GetRS(This.NomTabla)
		
			If .RecordCount > 0
				lnIdTipoCompDet 	= .Fields("IdTipoCompDet").Value
				lnPrefijo			= .Fields("Prefijo").Value

				*--Solo para disco
				If .Fields("IdEmpresa").value = 1
					If Not Empty(lnPrefijo)
						lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
					Endif
					If This.IsOk
						.Fields("NroFactura").Value	= lnNumLegal
					Endif
				Endif
				
			Endif

		Endwith
	
	Endif

	If This.IsOk
		If This.UsaManliba
			lcRet = This.insertarreal()
			If This.IsOk
				This.postinsertarreal()
			Endif
		ELSE
			
			lcRet = This.insertar()
		Endif
	Endif


*-- grabo el asiento
	If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
		With This.CrearNuevaEnt("ASCAsiento")
			.InsertarAsientos(lcXmlAsiento)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endwith
	ENDIF
	
	
*-- actualizo el stock si corresponde
	If This.IsOk And Not Empty(lcXmlStock)
		If This.XmlToRes(lcXmlStock)
			With This.Res.GetRS("MoviStock")
				If .RecordCount > 0
					.MoveFirst
					Do While Not .Eof
						.Fields("NroComprobante").Value 		= lnNumLegal
						.MoveNext
					Enddo
					.updatebatch
					.MoveFirst
				Endif
			Endwith
		Endif
		If This.IsOk
			This.Res.ReqFormats = 'TS.ATT'
			lcXmlStockN = This.Res.Save("MoviStock")
		ENDIF

		If This.IsOk And Not Empty(lcXmlStockN)
			This.InvocarOtraAPP( , "SGL", "MoviStock", "Insertar", lcXmlStockN, "MoviStock")
			If Not This.IsOk
				This.Err.SetFrom( This.Err, This.Err.Value)
			Endif
		Else
			This.Err.setnew( , "No se pudo generar el Xml para el movimmiento de stock" )
		Endif
	Endif

	If This.IsOk
		If This.Res.IsTable("CtaCteCliente")
			Local loRsCtaCte
				*--Actualizo si es que corresponde
				
				If This.IsOk
					This.Res.ReqFormats = 'DS.ADO'
					loRsCtaCte = this.res.getrs("CtaCteCliente")	
					loRsCtaCte.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(Str(lnNumLegal)), 8, "0" )
					lcXmlCtaCte = This.Res.Save("CtaCteCliente")	
				
					*--Inserto en la CtaCte	
					If This.isOk
						With This.CrearNuevaEnt('CtaCteCliente')
							.i_Insertar(lcXmlCtaCte)
							If Not.IsOk
								This.Err.SetFrom(.Err)
							Endif
						EndWith
					Endif
				Endif
			loRsCtaCte = Null
		Endif
	ENDIF

	
	lcRetorno =" "
	IF !EMPTY(lnNumLegal)
		lcRetorno = ALLTRIM(lnPrefijo) + "-" + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )
	ENDIF
	
	Return IIF(This.IsOk , lcRetorno , NUll)
Endfunc

*===================================================================
	Function ObtenerEmpresayRegion(lnIdb, lnIdEmpresa, lnIdRegion)
*===================================================================
	Local loRes

	loRes = This.Global.GetResource()
	This.InvocarOtraAPP( loRes, "MNL", "CC", "LeerxIdb", lnIdb)
	If This.IsOk
		With loRes.GetRS("CC")
			If .RecordCount > 0
				lnIdEmpresa = .Fields("IdEmpresa").Value
				lnIdRegion = .Fields("IdRegion").Value
			Else
				This.Err.setnew( 134, "No se pudo obtener la Empresa del CC" )
			Endif
		Endwith
	Endif
	loRes = Null

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function ObtenerEmpresa(lnIdb)
*===================================================================
	Local lnIdEmpresa, loRes

	loRes = This.Global.GetResource()
	This.InvocarOtraAPP( loRes, "MNL", "CC", "LeerxIdb", lnIdb)
	If This.IsOk
		With loRes.GetRS("CC")
			If .RecordCount > 0
				lnIdEmpresa = .Fields("IdEmpresa").Value
			Else
				This.Err.setnew( 135, "No se pudo obtener la Empresa del CC" )
			Endif
		Endwith
	Endif
	loRes = Null

	Return Iif(This.IsOk, lnIdEmpresa, Null)
Endfunc

*===================================================================
	Function ObtenerRegion(lnIdb)
*===================================================================
	Local lnIdRegion, loRes

	loRes = This.Global.GetResource()
	This.InvocarOtraAPP( loRes, "MNL", "CC", "LeerxIdb", lnIdb)
	If This.IsOk
		With loRes.GetRS("CC")
			If .RecordCount > 0
				lnIdRegion = .Fields("IdRegion").Value
			Else
				This.Err.setnew( 136, "No se pudo obtener la Region del CC" )
			Endif
		Endwith
	Endif
	loRes = Null

	Return Iif(This.IsOk, lnIdRegion, Null)
Endfunc

*===================================================================
	Function ObtenerCUITEmpresa(lnIdEmpresa)
*===================================================================
	Local lcCUIT
	Local lcXmlCUIT
	Local lcXmlStruct
	Local myres

	lcXmlCUIT = This.InvocarOtraAPP( "TS.ATT", "MNL", "Empresa", "ListarCUIT", This.Pais, This.Aplicacion)

	If This.IsOk
		lcXmlStruct = "IdEmpresa I, CUIT C(20), Descrip C(40)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"CursorTemp", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlCUIT)
	Endif

	If Used("CursorTemp") And Reccount("CursorTemp")> 0 then
		Select CursorTemp
		Locate For idEmpresa = lnIdEmpresa
		If Found()
			lcCUIT = CursorTemp.Cuit
		Else
			This.Err.setnew( 137, "No se encuentra la Empresa" )
		Endif
	Else
		This.Err.setnew( 138, "No se pudo obtener el CUIT de la Empresa" )
	Endif

	If Used("CursorTemp")
		Use In CursorTemp
	Endif

	lcXmlCUIT 	= Null
	myres		= Null

	Return Iif(This.IsOk, lcCUIT, Null)
Endfunc

*===================================================================
	Function ObtenerIdCliente(lcCUIT)
*===================================================================
	Local lnIdC
	Local lcXmlClientes
	Local lcXmlStruct
	Local myres
	Local lcParam

	lcParam = Substr(lcCUIT,1,2) + Substr(lcCUIT,4,8) + Substr(lcCUIT,13,1)

	lcXmlClientes = This.InvocarOtraAPP( , "MNC", "Cliente", "BuscarXCUIT", lcParam)

	If This.IsOk
		lcXmlStruct = "IdCliente I, IdTipoDoc I, NroDocumento C(20)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"Clientes", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlClientes)
	Endif

	If Used("Clientes") And Reccount("Clientes")> 0 then
		lnIdC = Clientes.IdCliente
	Else
		This.Err.setnew( 139, "No se pudo obtener el Id del Cliente" )
	Endif

	If Used("Clientes")
		Use In Clientes
	Endif

	lcXmlClientes 	= Null
	myres			= Null

	Return Iif(This.IsOk, lnIdC, Null)
Endfunc

*===================================================================
	Function ObtenerIdProveedor(lcCUIT)
*===================================================================
	Local lnIdP
	Local lcXmlProv
	Local lcXmlStruct
	Local myres

	lcXmlProv = This.InvocarOtraAPP( "TS.ATT", "MNP", "Prov", "BuscarXCUIT", lcCUIT)

	If This.IsOk
		lcXmlStruct = "IdP I, NumeroIdent C(20)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"Prov", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlProv)
	Endif

	If Used("Prov") And Reccount("Prov")> 0 then
		lnIdP = Prov.idp
	Else
		This.Err.setnew( 140, "No se pudo obtener el Id del Proveedor" )
	Endif

	If Used("Prov")
		Use In Prov
	Endif

	lcXmlProv 	= Null
	myres		= Null

	Return Iif(This.IsOk, lnIdP, Null)
Endfunc

*===================================================================
	Function TraerDatosCliente(lnidcliente)
*===================================================================
	Local lcXmlClientes
	Local lcXmlStruct
	Local myres

	lcXmlClientes = This.InvocarOtraAPP( "TS.ATT", "MNC", "Cliente", "BuscarxIdCliente", lnidcliente)

	If This.IsOk
*!*	lcXmlStruct = "IdCliente,NroCliente,Nombre,Apellido,Sexo,Nacionalidad,Estado, ";
*!*	+ "IdTipoPersona,TipoPersona,IdTipoDoc,DocDescrip,NroDocumento,idTipoDomicilio, ";
*!*	+ "TipoDomicilio,Calle,Nro,Piso,Oficina,CodPostal,idPais,idPosicionGeo, ";
*!*	+ "idOrden,IdNormalizador,Localidad,Municipio,Provincia, ";
*!*	+ "Pais,CondIVA,IdValor,TelCompleto,interno,IdGrupoAfinidad"
		lcXmlStruct = "Nombre C(40), Calle C(100), Nro C(10), Piso C(5), Oficina C(15), ";
			+ "idOrden I, IdTipoDoc I, NroDocumento C(20)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"Clientes", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlClientes)
	Else
		This.Err.setnew( 141, "No se pudieron obtener los datos del Cliente" )
	Endif

	lcXmlClientes 	= Null
	myres			= Null

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function TraerDatosImp(lnIdb)
*===================================================================
	Local lcXmlDatosImp
	Local lcXmlStruct
	Local myres

	lcXmlDatosImp = This.InvocarOtraAPP( "TS.ATT", "MNL", "CC", "ListarDatosImp", lnIdb)

	If This.IsOk
		lcXmlStruct = "Idb I, CC I, Descrip C(30), IdEmpresa I, IdRegion I, FhInicioActividades D, " ;
			+ "Calle C(40), Nro C(10), Piso C(5), Oficina C(5), Dpto C(3), CPostal C(15), IdOrden I, " ;
			+ "IIBB I, IIII I, IdTipoComp I, IdTipoCompDet I, TipoCAI C(1), CAI I, FhDesde D, FhHasta D, " ;
			+ "CalleBoca C(40), NroBoca C(10), PisoBoca C(5), OficinaBoca C(5), CPostalBoca C(15), IdOrdenBoca I, PD C(1), IdTipo C(1)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"DatosImp", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlDatosImp)
	Else
		This.Err.setnew( 142, "No se pudieron obtener los datos impositivos del CC" )
	Endif

	lcXmlDatosImp 	= Null
	myres			= Null

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
	Function TraerComisionesIC(lnIdEmpresaOrigen, lnIdEmpresaDestino)
*===================================================================
	Local lcXmlComisiones
	Local lcXmlStruct
	Local myres

	lcXmlComisiones = This.InvocarOtraAPP( "TS.ATT", "MNO", "Empresa", "LeerComisionIC", lnIdEmpresaOrigen, lnIdEmpresaDestino)

	If This.IsOk
		lcXmlStruct = "IdEmpresaD I, IdEmpresaH I, Sector C(1), Seccion C(1), ComisVenta N(15,2)"
		myres = This.Global.GetResource()
		myres.settabledef( 0, , ,"Comision", lcXmlStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXmlComisiones)
		Index On Sector + Seccion Tag Ppal
	Else
		This.Err.setnew( 143, "No se pudieron obtener las Comisiones" )
	Endif

	lcXmlComisiones 	= Null
	myres				= Null

	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================
* Reportes
	Function i_RPTListar(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlFactTerc, lcFactTercStruct, loResFactTerc

		If This.proclistarex("RPTListar",lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)

			lcXmlFactTerc = This.Res.Save()
				
				lcFactTercStruct = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(31), "+;
					"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
					"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
					"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
					"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
					"IdCliente I, Nombre C(40), Domicilio C(254), "+;
					"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
					"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, " +;	
					"Observaciones C(254)," +;
					"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
					"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
					"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
					"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1), NroCopia I"
				
				If Used ("FactTerc")
					Use in "FactTerc"
				EndIf 
				
				loResFactTerc = This.Global.GetResource()
				With loResFactTerc
					.SetTableDef( 0, , ,"FactTerc", lcFactTercStruct)
					.defaulttabletype = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlFactTerc, .F., 'FacturaCab')
					If Not loResFactTerc.IsOk
						This.Err.SetFrom(.Err, .Err.Value )
						Return .Null.
					Endif
				EndWith
				
				loResFactTerc = null

				If Used ("CodigoBarras")
					Use in "CodigoBarras"
				EndIf
					
				If This.ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,"FactTerc")
					This.Res.AddCursor ("CodigoBarras", "CodigoBarras")
					Return This.Res.Save()
				EndIf
		Endif
		Return .Null.
Endfunc
*=========================================================================================================0
Function i_RPTListarTerc (lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlFactTerc, lcFactTercStruct, loResFactTerc

		If This.proclistarex("RPTListarTerc",lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)

			lcXmlFactTerc = This.Res.Save()
				
				lcFactTercStruct = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(31), "+;
					"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
					"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
					"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
					"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
					"IdCliente I, Nombre C(40), Domicilio C(254), "+;
					"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
					"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
					"Observaciones C(254),"+;
					"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
					"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
					"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
					"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1), NroCopia I"
				
				If Used ("FactTerc")
					Use in "FactTerc"
				EndIf 
				
				loResFactTerc = This.Global.GetResource()
				With loResFactTerc
					.SetTableDef( 0, , ,"FactTerc", lcFactTercStruct)
					.defaulttabletype = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlFactTerc, .F., 'FacturaCab')
					If Not loResFactTerc.IsOk
						This.Err.SetFrom(.Err, .Err.Value )
						Return .Null.
					Endif
				EndWith
				
				loResFactTerc = null

				If Used ("CodigoBarras")
					Use in "CodigoBarras"
				EndIf
			
				If This.ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,"FactTerc")
					This.Res.AddCursor ("CodigoBarras", "CodigoBarras")
					Return This.Res.Save()
				EndIf
		Endif
		Return .Null.
ENDFUNC
*==================================================================
Function i_RPTListarTercxXML(lcXml,lcTag,lcEstado,lcOrigen)
* Para Reportes, retorna un xml
	Local lcXmlFactTerc, lcFactTercStruct, loResFactTerc
	Local LNIDEMPRESA, LNIDREGION
	
	If This.ProcListarEx("RPTListarTercxXML",lcXml,lcTag,lcEstado,lcOrigen)
		lcXmlFactTerc = This.Res.Save()
		lcFactTercStruct = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(31), "+;
				"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
				"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
				"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
				"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
				"IdCliente I, IdSucursal I, Nombre C(40), Domicilio C(254), "+;
				"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
				"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
				"Observaciones C(254), " +;
				"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
				"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
				"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
				"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1) , NroCopia I"

				If Used ("FactTerc")
					Use in "FactTerc"
				EndIf 

				loResFactTerc = This.Global.GetResource()
				With loResFactTerc
					.SetTableDef( 0, , ,"FactTerc", lcFactTercStruct)
					.defaulttabletype = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlFactTerc, .F., 'FacturaCab')
					If Not loResFactTerc.IsOk
						This.Err.SetFrom(.Err, .Err.Value )
						Return .Null.
					Endif
				EndWith
				
				loResFactTerc = null
				If Used ("CodigoBarras")
					Use in "CodigoBarras"
				ENDIF
				
				lnIdEmpresa = FactTerc.Idempresa
				lnIdRegion = FactTerc.IdRegion
				
				If This.ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,"FactTerc")
					This.Res.AddCursor ("CodigoBarras", "Codigo_Barras")
					Return This.Res.Save()
				EndIf
		Endif
		Return .Null.
ENDFUNC
*===================================================================

*=========================================================================================================0
Function i_RPTListarCarnes(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlFactTerc, lcFactTercStruct, loResFactTerc

		If This.proclistarex("RPTListarCarnes",lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)

			lcXmlFactTerc = This.Res.Save()
				
				lcFactTercStruct = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(31), "+;
					"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
					"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
					"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
					"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
					"IdCliente I, Nombre C(40), Domicilio C(254), "+;
					"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
					"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
					"Observaciones C(254),"+;
					"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
					"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
					"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
					"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1), NroCopia I"
				
				If Used ("FactTerc")
					Use in "FactTerc"
				EndIf 
				
				loResFactTerc = This.Global.GetResource()
				With loResFactTerc
					.SetTableDef( 0, , ,"FactTerc", lcFactTercStruct)
					.defaulttabletype = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlFactTerc, .F., 'FacturaCab')
					If Not loResFactTerc.IsOk
						This.Err.SetFrom(.Err, .Err.Value )
						Return .Null.
					Endif
				EndWith
				
				loResFactTerc = null

				If Used ("CodigoBarras")
					Use in "CodigoBarras"
				EndIf
					
				If This.ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,"FactTerc")
					This.Res.AddCursor ("CodigoBarras", "CodigoBarras")
					Return This.Res.Save()
				EndIf
		Endif
		Return .Null.
Endfunc

*===================================================================
*===================================================================
	Function ActuaMontoPend(lnIdTipoComp, lnIdb, lnIdFact, lymontofacturado, lcts)
*===================================================================
	If Not This.procejecutar( "ActuaMontoPend", lnIdTipoComp, lnIdb, lnIdFact, lymontofacturado, lcts)
		This.Err.setnew( 123, 'No se pudo actualizar el monto pendiente')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc
*===================================================================

*===================================================================
* Modificado 10MAY06 por BackOffice 
*===================================================================
*!*	*===================================================================
*!*		Function i_ListarxIdCliente(lnIdb, lnIdTipoComp, lnidcliente , lcOrigen)
*!*	*===================================================================
*!*	* Devuelve una lista XML de registros por Documento Raiz
*!*	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		If This.proclistar("ListarxIdCli", lnIdb, lnIdTipoComp, lnidcliente , lcOrigen)
*!*			Return This.Res.Save()
*!*		Endif
*!*		Return Iif(This.IsOk, '', Null)
*!*	Endfunc

*===================================================================
	Function i_ListarxIdCliente(lnIdb, lnIdTipoComp, lnidcliente, lcOrigen, lnIdSucursal)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
    IF EMPTY( lnIdSucursal )
      lnIdSucursal = 0
    ENDIF 
    
	If This.proclistarEx("ListarxIdCli", lnIdb, lnIdTipoComp, lnidcliente, lcOrigen, lnIdSucursal)
		Return This.Res.Save()
	ENDIF
	
	Return Iif(This.IsOk, '', Null)
EndFunc 
*===================================================================

*===================================================================
	Function i_ListarxPendientePagoIC(lnIdEmpresa)
*===================================================================
* Devuelve una lista XML de comprbantes IC pendientes de pago
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistar("ListarPendienteIC", lnIdEmpresa)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc
*===================================================================
*===================================================================
	Function i_ListarPendxXML(lcXml, lcTag)
* Servicio para BOF
	If This.proclistar("ListarPendxXML", lcXml, lcTag)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc
*===================================================================
*===================================================================
* Reportes - Libro Iva
	Function i_RPTLibroIvaComp(ldDesde,ldHasta,lnempresa,lnregion,lnTipo)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("RPTLibroIvaComp",ldDesde,ldHasta,lnempresa,lnregion,lnTipo)
		Return This.Res.Save()
	Endif
	Return .Null.
Endfunc
*===================================================================

*===========================================================
	Function i_CrearCursorCancelIC()
*===========================================================
	Local Res1,cXml1

* Crea el cursor para los documentos a cancelar
	Create Cursor curFacturaICCancel ( 	;
		idtipocompCancel I,;
		idbCancel I,;
		idFactCancel I,;
		MontoCancel Y,;
		ts c(24);
		)

	Res1 = This.Global.GetResource()
	Res1.SetReqFormats("DS.ADO")
	Res1.AddCursor ("curFacturaICCancel", "FacturaICCancel")
	cXml1 = Res1.Save()

	Use In curFacturaICCancel

	Res1 = Null

	Return cXml1

Endfunc
*====================================================================
	Function i_CancelarIC(lcXml)
*====================================================================
	Local lcRet

	lcRet = ""

	This.XmlToRes( lcXml)

	If This.IsOk
		With This.Res.GetRS("FacturaICCancel")
			If .RecordCount > 0
				.MoveFirst
				Do While This.IsOk And Not .Eof
					If Not This.procejecutar( "ModificarPendiente", .Fields("idTipoCompCancel").Value, ;
							.Fields("idbCancel").Value, .Fields("idFactCancel").Value, ;
							.Fields("MontoCancel").Value, .Fields("TS").Value)
						This.Err.setnew( 123, 'No se pudo cambiar el estado del comprobante')
					Endif
					.MoveNext
				Enddo
			Endif
		Endwith
	Endif

	Return Iif(This.IsOk, lcRet, Null)

Endfunc

*===================================================================
	Function i_ObtenerIdpIC(lnIdEmpresa, lcPais, lcAplicacion)
*===================================================================
	Local lnIdP, lcIdp, lcCuit
	This.Pais = lcPais
	This.Aplicacion = lcAplicacion
	lcCuit = This.ObtenerCUITEmpresa(lnIdEmpresa)
	If This.IsOk 
		lnIdP = This.ObtenerIdProveedor(lcCuit)
		If This.IsOk
			lcIdp = Alltrim(Str(lnIdp))
		EndIf 
	EndIf
	Return Iif(This.IsOk, lcIdP, Null)
Endfunc

*===================================================================
* Reportes - Libro Iva
	Function i_ListarCPE(lxClientes,lxTagClientes)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarCPE",lxClientes,lxTagClientes)
		Return This.Res.Save()
	Endif
	Return .Null.
Endfunc
*===================================================================
	Function i_CambiarEstadoEmitido(lnIdTipoComp, lnIdb, lnIdFact, lcEstado)
*===================================================================
	If Not This.procejecutar( "CambiarEstado", lnIdTipoComp, lnIdb, lnIdFact, lcEstado)
		This.Err.setnew( 181, 'No se pudo cambiar el estado de la Factura')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

*===================================================================

*===================================================================
	Function i_RPTListarNComp(lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta, lnIdTipoComp)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("RPTListarNComp",lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta, lnIdTipoComp)
		Return This.Res.Save()
	Endif
	Return .Null.
Endfunc
*===================================================================
	Function i_EliminarCancelIC(lcXml)
*====================================================================
	Local lcRet

	lcRet = ""

	This.XmlToRes( lcXml)

	If This.IsOk
		With This.Res.GetRS("FacturaICCancel")
			If .RecordCount > 0
				.MoveFirst
				Do While This.IsOk And Not .Eof
					If Not This.procejecutar( "RevertirPendiente", .Fields("idTipoCompCancel").Value, ;
							.Fields("idbCancel").Value, .Fields("idFactCancel").Value, ;
							.Fields("MontoCancel").Value, .Fields("TS").Value)
						This.Err.setnew( 123, 'No se pudo cambiar el estado del comprobante')
					Endif
					.MoveNext
				Enddo
			Endif
		Endwith
	Endif

	Return Iif(This.IsOk, lcRet, Null)

Endfunc

*===================================================================
	Function ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,lcCursor)
*!*------------------------------------------------------------------------------------
*!* Arma el Codigo de Barras necesario para los comprobantes legales AFIP - RG N° 1702

*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lnTipocompAfip
*!*------------------------------------------------------------------------------------
	Local lcCuitEmpresa, lnIdTipoComp, lnIdTipoCompDet, lnIdb, lnIdFact, lnPrefijo, lnNroCai, ldFechaVtoCai, ;
				lnDigitoVerif, lcCodigoBarras, loResEmpresa, lnTipoCompAfip
	Local LCCODIGOI2OF5
	Local lnTipocompAfip

	
		Create Cursor CodigoBarras (IdTipoComp I, Idb I, IdFact I, CharCodigo C(40))
		
		loResEmpresa = This.Global.GetResource()
		This.InvocarOtraAPP( loResEmpresa, "MNL", "Empresa", "LeerRptAd", lnIdEmpresa, lnIdRegion )
	
		If This.IsOk	
			With loResEmpresa.getrs("Empresa")
				If .RecordCount > 0 
					lcCuitEmpresa = Alltrim(.Fields("Cuit").Value)
				Else
					This.Err.SetNew( 1,"No se encuentra el Cuit de la Empresa")
				EndIf			
			EndWith
		Else
			This.Err.SetNew( ,"Error al Obtener Cuit de la Empresa")
		EndIf
	
		If This.IsOk
			Select &lcCursor
			Go Top
			Scan 
				lnIdTipoComp = &lcCursor..IdTipoComp
				lnIdTipoCompDet = &lcCursor..IdTipoCompDet
			
				If Not Empty(lnIdTipoComp) and Not Empty(lnIdTipoCompDet)
					*!* TipoComp Según la AFIP RG 1702
					With This.CrearNuevaEnt("AFIPrg1702")
						lnTipoCompAfip = .LeerTipoComp(lnIdTipoComp, lnIdTipoCompDet)
						If Not .IsOk
							This.Err.SetFrom( .Err, .Err.Value)
						Endif
					EndWith
					If This.IsOk
						lnIdb = &lcCursor..Idb 
						lnIdFact = &lcCursor..IdFact
						lnPrefijo = Val(Left(&lcCursor..NroComprobante,this.lnCifraPrefijo))
						lnNroCai = &lcCursor..NroCaiEmp
						ldFechaVtoCai = &lcCursor..FhVtoCaiEmp
						
						lcCodigoBarras = Strtran(lcCuitEmpresa,'-','') + Padl(Alltrim(lnTipoCompAfip),2,'0') + ;
								Padl(Alltrim(Str(lnPrefijo)),4,'0') + ;
								Padl(Alltrim(Str(lnNroCai,14)),14,'0') + ;
								Padl(Alltrim(Str(Year(ldFechaVtoCai))),4,'0') + ;
								Padl(Alltrim(Str(Month(ldFechaVtoCai))),2,'0') + ;
								Padl(Alltrim(Str(Day(ldFechaVtoCai))),2,'0')

						With This.CrearNuevaEnt("AFIPrg1702")						

							lnDigitoVerif  = .CalcularDigitoVerificador(lcCodigoBarras)
							
							lcCodigoBarras = lcCodigoBarras + Alltrim(Str(lnDigitoVerif))

							lcCodigoI2of5  = .ConvertirInterleaved2of5(lcCodigoBarras)

						EndWith
						
						Append Blank in CodigoBarras
						Replace IdTipoComp 	With lnIdTipoComp, ;
								Idb			With lnIdb, ;
								IdFact		With lnIdFact, ;
								CharCodigo	With lcCodigoI2of5 In CodigoBarras
					EndIf
				EndIf	
			EndScan
			
			loResEmpresa = null

		EndIf
		
		If This.IsOk 
			Return .T.
		Else 
			Return .F.
		EndIf
	Endfunc
	
	*===================================================================
	Function GenerarXMLAsientoTerceros (lnIdEmpOrigen,lnIdbAdmEmpOrigen,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , lcTipo, lnIdbAdmON)
	*===================================================================
	Local loRsTotalFijo, LORESSS, LORSMOT, loRsTotalVar, loRS As ADODB.RecordSet
	Local lnIdConcepto, lnImpuestos, lcCuentaContable
	Local lnIdbAdmHolding
	Local loRes, lcXml
	Local ldFhImpContable, loRsTotalCont, lnIdbCbleMotivo, lnImpBaseMotivo
	Local lnIdb
	LOCAL lnImporte, lnSS
	Local LNIDTIPOCOMP
	

	*--LCTipo
	*--N ON
	*--S Servicio
	*--C Carne
	*--A Artículos
	
	
	loRsTotalVar  = This.Res.GetRS("ComproTerTotalVar")
	loRsTotalCont = This.Res.GetRs("ComproTerTotalCont")
	loRsMot		  = This.Res.GetRs("ComproTerMotivo")
	loRsTotalFijo = This.Res.GetRs("ComproTerTotalFijo")
	loResSS		  = This.Res.GetRs("ComproTerTotalSS")


	This.GenerarCursorImpuestosClientes(This.CodigoPais)

	If This.IsOk
		loRS = This.Res.GetRS(This.NomTabla)
	Endif
	*-- Se comenta porque la fecha de imputación contable debe ser la del día de hoy. Viene en el Xml.
	*-- Diego Piña
*!*		If This.IsOk
*!*			ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdmEmpOrigen)
*!*		Endif

*!*		If This.IsOk
*!*			loRS.Fields("FhImpContable").Value	= ldFhImpContable
*!*		ENDIF


	ldFhImpContable = loRS.Fields("FhImpContable").Value
	lnIdb = loRS.Fields("idb").Value
	lnidTipoComp =  loRs.Fields("IdTipoComp").Value
	
	*-- Asientos Contables
	If This.IsOk
		With This.CrearNuevaEnt("ASCAsiento")

			If Not Used("ASCAsientos")
				.AsientoVacio()
			Endif

			*--SEBA ASIENTO!!!!
			If This.IsOk
				This.AscCab(1, lnIdb , lnIdTipoCompDet, lnIdEmpOrigen, ldFhImpContable)
			Endif
		
			*--DEBE
		
		
			Do Case lcTipo
			
			Case lcTipo = "C"
			
				*--- Facturas A Cobrar  
				If This.IsOk
					This.AscDet(1, lnIdbAdmEmpOrigen, "FACTURAS A COBRAR CARNES", IIF(lnidTipoComp <> 7, "D", "H"), lnTotalFacturado, , ,)
				Endif
		
			Case lcTipo = "S"
			
						*--- Facturas A Cobrar  
				If This.IsOk
					This.AscDet(1, lnIdbAdmEmpOrigen, "FACTURAS A COBRAR SERVICIOS", IIF(lnidTipoComp <> 7, "D", "H"), lnTotalFacturado, , ,)
				Endif
			
			
			Case lcTipo = "N"
		
						*--- Facturas A Cobrar  
				If This.IsOk
					This.AscDet(1, lnIdbAdmEmpOrigen, "PROVEEDORES", IIF(lnidTipoComp <> 7, "D", "H"), lnTotalFacturado, , ,)
				ENDIF
			
			
			*!* Diego Piña - Se agrega cuenta para artículos
			CASE lcTipo = "A"
			
						*--- Facturas a cobrar
				IF This.IsOk
					This.AscDet(1, lnIdbAdmEmpOrigen, "FACTURAS A COBRAR ARTICULOS", IIF(lnidTipoComp <> 7, "D", "H"), lnTotalFacturado, , , )
				ENDIF
			ENDCASE
					
	
	
			*--HABER
			
			*--- IVA Débito Fiscal
			If This.IsOk
				This.AscDet(1, lnIdbAdmEmpOrigen, "IVA VENTAS", IIF(lnidTipoComp <> 7, "H", "D") , lnIva)
			Endif
			
			IF lcTipo # "N"
				*--lnCP costo facturado sin impuestos para cada uno de los CC de Imputación
				If This.IsOk and loRsTotalCont.RecordCount > 0 Then 
					loRsTotalCont.MoveFirst
					DO While Not loRsTotalCont.EOF 
						lnIdbCbleMotivo = loRsTotalCont.Fields("IdbContable").Value
						lnImpBaseMotivo = loRsTotalCont.Fields("ImporteBase").Value
						If lnImpBaseMotivo > 0
							This.AscDet(1, lnIdbCbleMotivo, "MOTIVO", IIF(lnidTipoComp <> 7, "H", "D") , lnImpBaseMotivo, lnCuenta, lnSubCuenta)
						EndIf
						loRsTotalCont.MoveNext
					EndDo	
				ENDIF
			ELSE
				*-- Si no tiene SubCuenta, se toma el SS de la ON
				If Not Empty(loRsMot.fields("IdSubCuenta").value) And Not IsNull(loRsMot.fields("IdSubCuenta").value)
					lnImporte = loRsTotalFijo.Fields("CFACTSIMPIMPBASE").Value + ; 
								loRsTotalFijo.Fields("IMPINTIMPBASE").Value + ; 
								loRsTotalFijo.Fields("IVAEXENTOIMPBASE").value 
					This.AscDet(1, lnIdbAdmON, "MOTIVO ON", IIF(lnidTipoComp <> 7, "H", "D"), lnImporte, loRsMot.Fields("IdCuenta").Value, loRsMot.Fields("IdSubCuenta").Value)

				Else
					If loResSS.RecordCount > 0
						loResSS.MoveFirst 
						DO While Not loResSS.Eof
 							lnImporte = loResSS.Fields("ImporteBase").Value + ; 
 										loRsTotalFijo.Fields("IMPINTIMPBASE").Value + ; 
										loRsTotalFijo.Fields("IVAEXENTOIMPBASE").value 
 										
							lnSS	  = loResSS.Fields("SS").Value
							If This.IsOk
								This.AscDet(1, lnIdbAdmON, "MOTIVO ON", IIF(lnidTipoComp <> 7, "H", "D"), lnImporte, ;
											loRsMot.Fields("IdCuenta").Value, , INT(lnSS / 10) , MOD(lnSS,10)) 
							Else
								Exit 
							EndIf
							loResSS.MoveNext 											
						EndDo
					EndIf
				EndIf && not empty(loRs.Fields("IdSubCuenta").Value)

			ENDIF
	
			If This.IsOk
				This.AscDet(1, lnIdbAdmEmpOrigen, "IMPUESTOS INTERNOS", IIF(lnidTipoComp <> 7, "H", "D") , lnImpInt )
			Endif

			*-- Conceptos Var
			If This.IsOK and loRsTotalVar.RecordCount > 0 then
				loRsTotalVar.MoveFirst
				DO while Not loRsTotalVar.EOF
					lnIdConcepto = loRsTotalVar.Fields("IdConcepto").Value
					If This.Es_Impuesto(lnIdConcepto)
						lcCuentaContable = Alltrim(Impuestos.CuentaContable)
						If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then
							This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" )
							Exit
						Else
							lnImpuestos =  loRsTotalVar.Fields("ImporteBase").Value
							This.AscDet(1, lnIdbAdmEmpOrigen, lcCuentaContable, IIF(lnidTipoComp <> 7, "H", "D"), lnImpuestos)
						EndIf
					EndIf
					loRsTotalVar.MoveNext
				EndDo
			EndIf


			If This.IsOk
				loRes = This.Global.GetResource()
				loRes.ReqFormats = 'DS.ADO'
				loRes.AddCursor ("ASCAsientos", "ASCAsientos")
				loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
				lcXml = loRes.Save()
				lcXml = .PrepararInsertar(lcXml, .T.)
				If .Err.Value <> 0
					This.Err.setnew( , .Err.Msg)
				Endif
			Endif
		Endwith
	Endif

	
	
	If Used("AscAsientos")
		Use In AscAsientos
	Endif

	If Used("AscAsientosDet")
		Use In AscAsientosDet
	Endif			
	
	loRsTotalVar 	= Null
	loRes 			= Null
	loRS 			= Null
	loRsTotalCont	= Null
	LoRsMot			= Null
	LoResSS			= Null


	Return Iif(This.IsOk,lcXml,Null)
Endfunc

	*===================================================================
	*- Servicio para BOF, por Esteban Martínez 12/02/2005 
	Function i_CambEstadoxXml(lcXml, lcTag, lcEstado) 
		*===================================================================
		*-- Cambia el Estado de las Facturas por Xml con control de concurrencia 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("CambEstadoxXml", lcXml, lcTag, lcEstado) 

		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===================================================================
	*- Servicio para BOF, por Esteban Martínez 12/02/2005 
	Function i_ActPendyEstxXml(lcXml, lcTag) 
		*===================================================================
		*-- Actualiza el MontoPendiente y el Estado de las Facturas por Xml con control de concurrencia 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("ActPendyEstxXml", lcXml, lcTag) 

		Return Iif(This.IsOk,'',Null)
	Endfunc

	
	
	
	*--Servicio Nuevo Para insetar en la CtaCte del CLIENTE 04/08/2005
	*===================================================================
	Function PrepararCtaCteCli()
	*===================================================================
		Local lcXmlCtaCte 
		Local loRsCab as adodb.recordset, loRsCtaCte as adodb.recordset
		Local loRsCabTot as adodb.recordset, loRes
		Local lnCC, lcCC, lnIdNro
	
		
		If This.IsOk
			loRsCab = This.Res.GetRs(This.NomTabla)
			loRsCabTot = This.Res.GetRs('ComproTerTotalfijo')
		Endif

		If This.IsOk
			This.InvocarOtraApp( This.Res, "MNL", "CC", "LeerxIdb", loRsCab.Fields("Idb").Value)
			If This.IsOk
				With This.Res.GetRs("CC")
					If .RecordCount > 0
						lnCC = .Fields("CC").Value
					Else
						This.Err.SetNew( 180, "No se puede obtener el CC" )
					Endif
				EndWith
			Endif
		EndIf



		If This.isOk
			With This.CrearNuevaEnt('CtaCteCliente')
				
				lcXmlCtaCte = .CrearCursores()			
				
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
				
				If This.IsOk
					lnIdNro = .ObtenerIdInterno()
			
					*--26/11 
					If Not .IsOk
						This.Err.SetFrom( .Err )
					EndIf
							
				EndIf
			EndWith
		EndIf	
			
			

 
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)
			loRsCtaCte = This.Res.GetRs("CtaCteCliente")	
			With loRsCtaCte
				.AddNew
				.Fields("IdNro").value			= lnIdNro
				.Fields("IdEmpresa").value		= loRsCab.Fields("IdEmpresa").Value 
				.Fields("IdRegion").value 		= loRsCab.Fields("IdRegion").Value 
				.Fields("IdP").value 			= Null
				.Fields("Division").value 		= Null
				.Fields("IdCliente").value      = loRsCab.Fields("IdCliente").Value 
				.Fields("Estado").value 		= "A"
				.Fields("CC").value 			= lnCC
				
							
				*--Ver---
				.Fields("IdTipoCompInt").value 	= loRsCab.Fields("idtipocomp").Value  
				.Fields("IdbCompInt").value 	= loRsCab.Fields("Idb").Value 
				.Fields("IdMovInt").value 		= loRsCab.Fields("IdFact").Value 
				.Fields("FhGener").value 		= loRsCab.Fields("FhGeneracion").Value 
				.Fields("IdTipoCompExt").value 	= loRsCab.Fields("IdTipoCompDet").Value 				
				.Fields("NroCompExt").value 	= PADL(ALLTRIM(lorscab.Fields("Prefijo").Value),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(STR(loRsCab.Fields("nrofactura").Value)), 8, "0" )
				


				.Fields("FhVto").value 			= loRsCab.Fields("FhGeneracion").Value 
				.Fields("FhImpCont").value 		= loRsCab.Fields("FhImpContable").Value 
				
				.Fields("Moneda").value 		= 1
				.Fields("CoefMoneda").value 	= 1 &&--loRsCab.Fields("ValorConv").Value
				
				
				
				*-- Diego Piña: (23/02/2006) - Si es NC cambiar el signo
				*!*If loRsCab.Fields("IdTipoCompDet").Value  = 47	
				IF loRsCab.Fields("IdTipoComp").Value = 7
					.Fields("MontoMonedaOrigen").value = (-1) * loRsCabTot.Fields("TotalImp").Value 
					.Fields("MontoActual").value 	   = (-1) * loRsCabTot.Fields("TotalImp").Value 
					.Fields("MontoNeto").value 		   = (-1) * loRsCabTot.Fields("CFactSimpImp").Value 
					.Fields("Impuestos").value 		   = (-1) * (loRsCabTot.Fields("TotalImp").Value - loRsCabTot.Fields("CFactSimpImp").Value)
					.Fields("MontoBruto").value 	   = (-1) * loRsCabTot.Fields("TotalImp").Value 
				ELSE
					.Fields("MontoMonedaOrigen").value = loRsCabTot.Fields("TotalImp").Value 
					.Fields("MontoActual").value 	   =  loRsCabTot.Fields("TotalImp").Value 
					.Fields("MontoNeto").value 		   =  loRsCabTot.Fields("CFactSimpImp").Value 
					.Fields("Impuestos").value 		   =  loRsCabTot.Fields("TotalImp").Value - loRsCabTot.Fields("CFactSimpImp").Value
					.Fields("MontoBruto").value 	   =  loRsCabTot.Fields("TotalImp").Value 
				Endif
				
			EndWith
		Endif


		
		loRsCab 	= null
		loRsCtaCte 	= null
		loRsCabTot 	= null
		
		Return Iif(This.IsOk,"", null)

ENDFUNC


*===================================================================
Function i_insertarCarnes (lcXml,lcPais) 
*===================================================================
	ForzarSubEnt = "ComproTerTotal,ComproTerDoc,ComproTerMotivo,Comprotertotalcont,ComproTerArti"
	Local loRS As ADODB.RecordSet, loRsArt As ADODB.RecordSet
	Local loRsFijo As ADODB.RecordSet, loRsVar As ADODB.RecordSet
	Local loRsTotalFijo As ADODB.RecordSet, loRsTotalVar As ADODB.RecordSet
	Local loRsSS As ADODB.RecordSet
	Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo
	Local lcResult, lcRet
	Local lcXml, lcXmlStock, lcXmlAsiento
	Local lnIdb, lnIdTipo, llGeneraMoviStock ,loRsMot
	Local lcXmlArticulos, lnId

	Local lnporcIVA, lnSSant, lnSumaSs, lnSumaSSB, lnSumaTotal, lnSumaTotalB, lnIva, lnIvaB
	This.CodigoPais = lcPais
	
	*-- prepara datos y subentidades
	If This.XmlToRes(lcXml)
		This.PrepararSubEnt()
	Endif

	If This.IsOk
		loRS 		= This.Res.GetRS(This.NomTabla)
		
		loRsArt 	= This.Res.GetRS("ComproTerArti")
		loRsFijo 	= This.Res.GetRS("ComproTerArtiFijo")
		loRsVar 	= This.Res.GetRS("ComproTerArtiVar")

		loRsSS 		= This.Res.GetRS("ComproTerTotalSS")
		loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")

		loRsTotalVar = This.Res.GetRS("ComproTerTotalVar")
		loRsMot      = This.Res.GetRS("ComproTerMotivo")
	ENDIF
	
	*-- Guardo un xml de los artículos antes que sufra updates para luego controlar el stock
	lcXmlArticulos = this.res.save("ComproTerArti")

	*-- tomo algunos datos y cargo otros
	If This.IsOk And loRS.RecordCount > 0 then
		This.IdTipoComp = loRS.Fields("IdTipoComp").Value
		lnIdEmpresa		= loRS.Fields("IdEmpresa").Value
		lnIdRegion 		= loRS.Fields("IdRegion").Value
		lnIdb 			= loRS.Fields("Idb").Value

		loRS.Fields("Emision").Value 	= "A"
		loRS.Fields("Estado").Value 	= ESTADO_FACTER_GENERADA
		loRS.Fields("Origen").Value 	= "C"  &&Ver el tipo que le corresponde
				
	
		loRS.Fields("MontoPendiente").Value        = loRsTotalFijo.Fields("totalimp").Value
		loRS.Fields("MontoOriginal").Value 	       = loRsTotalFijo.Fields("totalimp").Value
		loRsTotalFijo.Fields("totalimpBase").Value = loRsTotalFijo.Fields("totalimp").Value
	
		loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = loRsTotalFijo.Fields("CBrutoImp").Value
		loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = loRsTotalFijo.Fields("CPrecioImp").Value
		loRsTotalFijo.Fields("CFactImpBase").Value 		 = loRsTotalFijo.Fields("CFactImp").Value
		loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = loRsTotalFijo.Fields("CFactSImpImp").Value
		loRsTotalFijo.Fields("CNetoImpBase").Value 		 = loRsTotalFijo.Fields("CNetoImp").Value 
		loRsTotalFijo.Fields("RecImpBase").Value 		 = loRsTotalFijo.Fields("RecImp").Value 
		loRsTotalFijo.Fields("RecFinImpBase").Value 	 = loRsTotalFijo.Fields("RecFinImp").Value
		loRsTotalFijo.Fields("OtrosGastosImpBase").Value = loRsTotalFijo.Fields("OtrosGastosImp").Value
		loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = loRsTotalFijo.Fields("DtoCajaImp").Value
		loRsTotalFijo.Fields("IVAImpBase").Value 		 = loRsTotalFijo.Fields("IVAImp").Value 
		loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = loRsTotalFijo.Fields("IVAExentoImp").Value
		
		*-- traigo el idb de la administración
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		Endif

		*-- traigo el prefijo
		If This.IsOk
			*-- Se obtiene el prefijo del CC y no de la administración
			*-- lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm)		
			lnPrefijo = This.ObtenerPrefijoInterno(lnIdb)
			*-- cargo el prefijo
			If This.IsOk
				loRS.Fields("Prefijo").Value = lnPrefijo
			Endif
		Endif

		*-- obtengo el IVA
		If This.IsOk
			lnporcIVA = This.ObtenerIva()
		Endif

		*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		Endif
	 

	Endif

	*--Valorizacion de Articulos
	If This.IsOk
		loRsArt.Sort = "SS ASC"

		lnSumaTotal  = 0
		lnSumaTotalB = 0

		If loRsArt.RecordCount > 0

			loRsArt.MoveFirst
			Do While (Not loRsArt.Eof)
				lnSSant = loRsArt.Fields("SS").Value

				lnSumaSs  = 0
				lnSumaSSB = 0

				Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)

*!*						loRsFijo.AddNew
*!*						loRsFijo.Fields("Id").Value 			    = loRsArt.Fields("Id").Value
*!*						loRsFijo.Fields("Scanning").Value 		    = loRsArt.Fields("Scanning").Value
*!*						loRsFijo.Fields("UxB").Value 			    = loRsArt.Fields("UxB").Value
*!*						loRsFijo.Fields("SS").Value 			    = loRsArt.Fields("SS").Value
*!*						loRsFijo.Fields("Cantidad").Value 		    = loRsArt.Fields("Cantidad").Value
*!*						loRsFijo.Fields("IdInt").Value 			    = loRsArt.Fields("IdInt").Value
*!*						loRsFijo.Fields("TotalImpBase").Value 	    = loRsArt.Fields("CostoPrecio").Value &&loRsArt.Fields("CostoUnitario").Value * loRsArt.Fields("Cantidad").Value
*!*						loRsFijo.Fields("CBrutoImpBase").Value 	    = 0.01 && Por ahora fijo
*!*						loRsFijo.Fields("CPrecioImpBase").Value     = loRsArt.Fields("CostoPrecio").Value / loRsArt.Fields("CostoUnitario").Value &&loRsArt.Fields("CostoPrecio").Value
*!*						loRsFijo.Fields("CFactImpBase").Value 	    = 0.01
*!*						loRsFijo.Fields("CFactSImpImpBase").Value   = loRsArt.Fields("CostoPrecio").Value / loRsArt.Fields("CostoUnitario").Value &&loRsArt.Fields("CostoPrecio").Value
*!*						loRsFijo.Fields("CNetoImpBase").Value 	    = 0.01
*!*						loRsFijo.Fields("RecImpBase").Value 	    = 0.01
*!*						loRsFijo.Fields("RecFinImpBase").Value 	    = 0.01
*!*						loRsFijo.Fields("OtrosGastosImpBase").Value = 0.01
*!*						loRsFijo.Fields("DtoCajaImpBase").Value 	= 0.01
*!*						loRsFijo.Fields("IVAImpBase").Value 		= 0.01 && +
*!*						loRsFijo.Fields("IVAExentoImpBase").Value   = 0.01
*!*						loRsFijo.Fields("ImpIntImpBase").Value 	    = 0.01 && +
*!*						loRsFijo.Fields("TotalImp").Value 		    = loRsArt.Fields("CostoPrecio").Value &&loRsArt.Fields("CostoUnitario").Value * loRsArt.Fields("Cantidad").Value
*!*						loRsFijo.Fields("CBrutoImp").Value 		    = 0.01
*!*						loRsFijo.Fields("CPrecioImp").Value 		= loRsArt.Fields("CostoPrecio").Value / loRsArt.Fields("CostoUnitario").Value &&loRsArt.Fields("CostoPrecio").Value
*!*						loRsFijo.Fields("CFactImp").Value 		    = 0.01
*!*						loRsFijo.Fields("CFactSImpImp").Value 	    = 0.01 && +
*!*						loRsFijo.Fields("CNetoImp").Value 		    = 0.01
*!*						loRsFijo.Fields("RecImp").Value 			= 0.01
*!*						loRsFijo.Fields("RecFinImp").Value 		    = 0.01
*!*						loRsFijo.Fields("OtrosGastosImp").Value 	= 0.01
*!*						loRsFijo.Fields("DtoCajaImp").Value 		= 0.01
*!*						loRsFijo.Fields("IVAImp").Value 			= 0.01 && +
*!*						loRsFijo.Fields("IVAExentoImp").Value 	    = 0.01
*!*						loRsFijo.Fields("ImpIntImp").Value 		    = 0.01 && +

*!*						lnSumaSs  = lnSumaSs + loRsFijo.Fields("TotalImp").Value
*!*						lnSumaSSB = lnSumaSSB + loRsFijo.Fields("TotalImpBase").Value

					lnId = loRsArt.Fields("Id").Value
					loRsFijo.Filter = 'Id= ' + Transform(lnId)

					IF EMPTY(LoRsFijo.Fields("Cantidad").Value)
						loRsFijo.Fields("Cantidad").Value 		    = loRsArt.Fields("Cantidad").Value
					ENDIF
					IF EMPTY(LoRsFijo.Fields("SS").Value) OR LoRsFijo.Fields("SS").Value = 0
						loRsFijo.Fields("SS").Value 			    = loRsArt.Fields("SS").Value
					ENDIF
					IF EMPTY(loRsFijo.Fields("IdInt").Value)
						loRsFijo.Fields("IdInt").Value 			    = loRsArt.Fields("IdInt").Value
					ENDIF
					IF EMPTY(loRsFijo.Fields("TotalImp").Value)
						loRsFijo.Fields("TotalImp").Value 		    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("TotalImpBase").Value)
						loRsFijo.Fields("TotalImpBase").Value 	    = loRsFijo.Fields("TotalImp").Value
					ENDIF
					IF EMPTY(loRsFijo.Fields("CBrutoImpBase").Value)
						loRsFijo.Fields("CBrutoImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CPrecioImpBase").Value)
						loRsFijo.Fields("CPrecioImpBase").Value     = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CFactImpBase").Value)
						loRsFijo.Fields("CFactImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CFactSImpImpBase").Value)
						loRsFijo.Fields("CFactSImpImpBase").Value   = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CNetoImpBase").Value)
						loRsFijo.Fields("CNetoImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("RecImpBase").Value)
						loRsFijo.Fields("RecImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("RecFinImpBase").Value)
						loRsFijo.Fields("RecFinImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("OtrosGastosImpBase").Value)
						loRsFijo.Fields("OtrosGastosImpBase").Value = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("DtoCajaImpBase").Value)
						loRsFijo.Fields("DtoCajaImpBase").Value 	= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("IVAImpBase").Value)
						loRsFijo.Fields("IVAImpBase").Value 		= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("IVAExentoImpBase").Value)
						loRsFijo.Fields("IVAExentoImpBase").Value   = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("ImpIntImpBase").Value)
						loRsFijo.Fields("ImpIntImpBase").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CBrutoImp").Value)
						loRsFijo.Fields("CBrutoImp").Value 		    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CPrecioImp").Value)
						loRsFijo.Fields("CPrecioImp").Value 		= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CFactImp").Value)
						loRsFijo.Fields("CFactImp").Value 		    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("CFactSImpImp").Value)
						loRsFijo.Fields("CFactSImpImp").Value 	    = 0.01 
					ENDIF
					IF EMPTY(loRsFijo.Fields("CNetoImp").Value)
						loRsFijo.Fields("CNetoImp").Value 		    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("RecImp").Value)
						loRsFijo.Fields("RecImp").Value 			= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("RecFinImp").Value)
						loRsFijo.Fields("RecFinImp").Value 		    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("OtrosGastosImp").Value)
						loRsFijo.Fields("OtrosGastosImp").Value 	= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("DtoCajaImp").Value)
						loRsFijo.Fields("DtoCajaImp").Value 		= 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("IVAImp").Value)
						loRsFijo.Fields("IVAImp").Value 			= 0.01 
					ENDIF
					IF EMPTY(loRsFijo.Fields("IVAExentoImp").Value)
						loRsFijo.Fields("IVAExentoImp").Value 	    = 0.01
					ENDIF
					IF EMPTY(loRsFijo.Fields("ImpIntImp").Value)
						loRsFijo.Fields("ImpIntImp").Value 		    = 0.01
					ENDIF
					
					*-- Para que no sume varias veces el 0.01
					IF NOT EMPTY(lnSumaSs) AND loRsFijo.Fields("TotalImp").Value = 0.01
						lnSumaSs = lnSumaSs
					ELSE
						lnSumaSs = lnSumaSs + (loRsFijo.Fields("TotalImp").Value * loRsFijo.Fields("Cantidad").Value)
					ENDIF
					
					*-- Para que no sume varias veces el 0.01
					IF NOT Empty(lnSumaSSB) AND loRsFijo.Fields("TotalImpBase").Value = 0.01
						lnSumaSSB = lnSumaSSB
					ELSE
						lnSumaSSB = lnSumaSSB + (loRsFijo.Fields("TotalImpBase").Value * loRsFijo.Fields("Cantidad").Value)
					ENDIF						
					
					loRsFijo.Filter = ''
					loRsArt.MoveNext

				ENDDO

				If Not Empty(lnSumaSSB)
					loRsSS.AddNew
					loRsSS.Fields("SS").Value 				= lnSSant
					loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL)
					loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL)
					
				Endif

			Enddo
		ENDIF
		
		*-- Obtengo el Tipo del CC y seteo la marca para el movimiento de stock
		If This.IsOk
			lnIdTipo = This.ObtenerTipoCC(lnIdb)
			If This.IsOk And (lnIdTipo = 'C' Or lnIdTipo = 'D')
				llGeneraMoviStock = .F.
			Else
				llGeneraMoviStock = .T.
			Endif
		ENDIF

		*-- Genero el Xml del Stock si corresponde
		If This.IsOk And llGeneraMoviStock

			IF this.ControlStock(lcXmlArticulos, lnIdb)
				lcXmlStock = This.PrepararMoviStock()
			ENDIF
		ENDIF
		
	ENDIF
	
	
	Local lnTotalFacturado ,  lnIVAExento , lnCP , lnIva ,lnIdEmpOrigen ,lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta

	*--Seba 10/02/2005
	If This.IsOk
		lnIdEmpOrigen     = loRs.Fields("IdEmpresa").Value
		lnIdTipoCompDet   = loRs.Fields("idTipoCompDet").Value 
		lnTotalFacturado  = loRsTotalFijo.Fields("totalimpbase").Value
		lnIVAExento       = loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnCP              = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
		lnIva             = loRsTotalFijo.Fields("ivaimpbase").Value
		lnImpInt          = loRsTotalFijo.Fields("impintimp").Value
		lnCuenta          = loRsMot.Fields("idCuenta").value
		lnSubCuenta       = loRsMot.Fields("idSubCuenta").value
		
		If This.IsOk
			lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen,lnIdbAdm ,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , "C")
		Endif
	Endif


	*--Grabo en la Cuenta Corriente 
	If This.IsOK
		This.PrepararCtaCteCli()	
	Endif

*-- si corresponde genera mensaje para BizTalk del evento actual
	If This.IsOk And This.AutoGenerarMsgBts
		This.GenerarMsgBtsFromTables(lcXml, "Upsert", "I")
	Endif

*-- Solo si esta grabando en tablas temporales ...
	If This.IsOk And This.UsaManliba
*-- Prepara para grabar en tablas temporales ...
		*-- Se agregan los siguientes campos ya que en la tabla de manliba están, pero en la original de facturación no.
		
		This.PrepGuardarMan(betipovalinse)
*-- Llamo al insertar de detalles en Manliba ...
		If This.IsOk
			This.InsertarTMP()
		Endif
	Endif

*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
*-- se hace depues de la inserrccion en manliba para poder utilizar
*-- PrepGuardarMAN para hacer otras modificaciones !!!
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.Res.ReqFormats     = 'DS.ADO'
		This.Res.ReqFormatsUpda = 'UP.ADO'
*lcXml = This.Res.Save(This.NomEntidad,'*')
		lcXml = This.Res.Save(This.NomEntidad,"CtaCteCliente")
	Endif

*-- invoca al componente transaccional y retorna
	If This.IsOk
		lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlAsiento, lcXmlStock )
	Endif

*-- Devuelvo el IdFact
	If This.IsOk
		lcRet = Alltrim(Str(This.idinterno))
	Endif

*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
	If This.UsaManliba
		This.EliminarTMP()
	Endif

	loRS 			= Null
	loRsArt 		= Null
	loRsFijo 		= Null

	loRsVar 		= Null

	loRsSS 			= Null
	loRsTotalFijo 	= Null

	loRsTotalVar 	= Null

	Return Iif(This.IsOk, lcResult , Null)
Endfunc
*===================================================================
Function i_ActualizarCopias(lcxml, lctag)
	If this.procejecutar('ActualizarCopias', lcxml,lctag)
		Return ''
	ENDIF
	Return null
Endfunc
*===================================================================


*================================================================================
	FUNCTION ControlStock(lcXml, lnIdb)
*--------------------------------------------------------------------------------
*	Diego Piña: 16/11/2005 - Para generar una factura a terceros por artículos
*================================================================================
		LOCAL LoResAux, lcLogError
		LOCAL lcXMLArts, lcTagXMLArts
			
		lcLogError = "" && Recolecta los artículos que no tienen stock suficiente para mostrar el mensaje
	
		IF USED("ComproTerArti")
			USE IN ComproTerArti
		endif

		LoResAux = This.Global.GetResource()
		LoResAux.ReqFormats = 'DS.ADO'
		LoResAux.DefaultTableType = "C"
		LoResAux.Load(lcXml) && XML de artículos
		LoResAux = NULL

		*--Armo XML de Artículos con los tres campos que necesita el SP
		SELECT id, scanning, uxb FROM ComproTerArti INTO CURSOR Arts
		LoResAux = createobject('CRES')
		loResAux.ReqFormats = 'TS.ATT'
		loResAux.DefaultTableType = 'C'
		loResAux.Addcursor("Arts")
		lcTagXMLArts = "Arts"
		lcXMLArts = loResAux.Save()
	
		*-- Reseteo y le doy formato al res para traer los datos de stock
		loResAux.reset
		loResAux.SetTableDef(0, , ,'ArticulosStock', 'Idb I, Id I, Scanning c(20), UxB I, CantStock I')
		loResAux.ReqFormats = 'TS.ATT'
		loResAux.DefaultTableType = 'C'
		
		If This.IsOk
			*-- Listo el stock de los artículos
			This.InvocarOtraAPP(LoResAux, "SGL", "Stock", "ListarxidbIdScUxbxXML", lnIdb, "S", lcXMLArts, lcTagXMLArts)
			If This.IsOk
				*--Recorro los artículos e intento buscar su correspondiente stock (puede no venir si no está en la tabla)
				SELECT ComproTerArti
				SCAN
					SELECT ArticulosStock
					LOCATE FOR id = ComproTerArti.id AND scanning = ComproTerArti.scanning AND UxB = ComproTerArti.UxB
					IF FOUND()
						*-- Si lo encontró pero la cantidad es menor a la ingresada, agrega el artículo al mensaje
						IF ComproTerArti.Cantidad > ArticulosStock.cantStock
							lclogerror = lclogerror + "El Stock es Insuficiente para el Art. id " + ALLTRIM(STR(ComproTerArti.id)) + " - scanning " + ALLTRIM(ComproTerArti.scanning) + " - UxB " + alltrim(STR(ComproTerArti.uxb)) + " - Stock = " + ALLTRIM(STR(ArticulosStock.cantStock)) + CHR(13)
						ENDIF
					ELSE
						*-- Si no lo encontró agrega el artículo al mensaje
						lclogerror = lclogerror + "El Stock es Insuficiente para el Art. id " + ALLTRIM(STR(ComproTerArti.id)) + " - scanning " + ALLTRIM(ComproTerArti.scanning) + " - UxB " + alltrim(STR(ComproTerArti.uxb)) + " - Stock = 0" + CHR(13)
					ENDIF
				ENDSCAN
				
				IF !EMPTY(lcLogError)
					*-- Genera un error con los artículos que no tienen stock suficiente
					This.Err.setnew( , lcLogError)
					RETURN .F.
				ENDIF
				
			ELSE
				RETURN .F.
			ENDIF
		ELSE
			RETURN .F.
		ENDIF
		
		LoResAux = NULL
		
		RETURN .T.

	ENDFUNC	

*===================================================================
Function i_AprobarFacturasTerc (lnIdTipoComp, lnIdb, lnIdFact)
	Local loRsTotalFijo, loRsTotalVar, LORS, LORSVAR, LORSMOT, LORSFIJO, LORSSS
	Local lnTotalFacturado, lnIVAExento, lnCP, lnIva, lnIdEmpOrigen, lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta, lnIdRegionOrigen
	LOCAL lnIdbAdm, lcXMLAsiento, LCXML, LCRET
		
	This.Res.SetFormat("DS.ADO")
	
	*--Traigo los datos de la valorizacion
	This.LeerCompletoApr(lnIdTipoComp, lnIdb, lnIdFact)				

	If This.IsOk
		loRS 		  = This.Res.GetRS(This.NomTabla)
		loRsVar 	  = This.Res.GetRS("ComproTerArtiVar")
		loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")
		loRsTotalVar  = This.Res.GetRS("ComproTerTotalVar")
		loRsMot       = This.Res.GetRS("ComproTerMotivo")
	Endif
			
	*====Parámetros para el asiento
	If This.IsOk
		lnIdEmpOrigen    = loRs.Fields("IdEmpresa").Value
		lnIdRegionOrigen = loRs.Fields("IdRegion").Value
		lnIdTipoCompDet  = loRs.Fields("idTipoCompDet").Value 
		lnTotalFacturado = loRsTotalFijo.Fields("totalimpbase").Value
		lnIVAExento      = loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnCP             = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
		lnIva            = loRsTotalFijo.Fields("ivaimpbase").Value
		lnImpInt         = loRsTotalFijo.Fields("impintimp").Value
		lnCuenta         = loRsMot.Fields("idCuenta").value
		lnSubCuenta      = loRsMot.Fields("idSubCuenta").value
	ENDIF
	
	*-- traigo el idb de la administración
	If This.IsOk
		lnIdbAdm = This.ObtenerAdminReg(lnIdEmpOrigen, lnIdRegionOrigen)
	Endif
	
	*====Creo el asiento
	If This.IsOk
		lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen, lnIdbAdm, lnIdTipoCompDet, lnTotalFacturado, ;
													  lnIVAExento, lnCP, lnIva, lnCuenta, lnImpInt, lnSubCuenta ,"S")
	Endif

	*-- Creo la ctaCte: Te sube al Res un Rs de la CtaCte
	If This.IsOK
		This.PrepararCtaCteCli()	
	Endif
	
	*-- Levanta el Res modificado y vuelve a realizar el SAVE...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.ReqFormats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,"CtaCteCliente")
		Endif
			
	If This.IsOk
		lcRet = T_AprobarFacturasTerc(lcXml,lcXmlAsiento)
	Endif		
		
	loRsTotalFijo	= Null
	loRsTotalVar	= Null
	loRsMot			= Null
	loRS 			= Null
	loRsVar			= Null
	loRsFijo 		= Null
	loRsVar 		= Null
	loRsSS 			= Null
	

	Return Iif(This.IsOk, lcRet, Null)
	
ENDFUNC
*==================================================================

*==================================================================
Function T_AprobarFacturasTerc(lcXml, lcXmlAsiento)
	Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
	Local lcRet
	Local LCXMLCTACTE
	Local loRsCtaCte

	lcRet = Null

	*-- prepara datos y subentidades
	ForzarSubEnt = "ComproTerTotal, ComproTerDoc, ComproTerMotivo, Comprotertotalcont"
	
	If This.XmlToRes(lcXml)
		This.PrepararSubEnt()
	Endif

	*-- revalida
	If This.IsOk
		This.revalidar(betipovalinse)
	Endif

	*-- Obtengo y grabo el número legal (NroFactura)
	With This.Res.GetRS(This.NomTabla)
		If .RecordCount > 0
			lnIdTipoCompDet 	= .Fields("IdTipoCompDet").Value
			lnPrefijo			= .Fields("Prefijo").Value

			If Not Empty(lnPrefijo)
				lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
			Endif

			If This.IsOk
				.Fields("NroFactura").Value	= lnNumLegal
				.Fields("Estado").value = "A"
			Endif
		Endif
	Endwith

	If This.IsOk
		This.Modificar()
	Endif
	
	*-- grabo el asiento
	If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
		With This.CrearNuevaEnt("ASCAsiento")
			.InsertarAsientos(lcXmlAsiento)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endwith
	Endif

	If This.IsOk
		If This.Res.IsTable("CtaCteCliente")
			*--Actualizo si es que corresponde
			If This.IsOk
				loRsCtaCte = this.res.getrs("CtaCteCliente")	
				loRsCtaCte.Fields("NroCompExt").Value = lnNumLegal
				lcXmlCtaCte = This.Res.Save("CtaCteCliente")	
			
				*--Inserto en la CtaCte	
				If This.isOk
					With This.CrearNuevaEnt('CtaCteCliente')
						.i_Insertar(lcXmlCtaCte)
						If Not.IsOk
							This.Err.SetFrom(.Err)
						ENDIF
					ENDWITH
				ENDIF
			ENDIF
		ENDIF
	ENDIF		
	
	loRsCtaCte = Null
	
	RETURN iif(This.isok, lnNumLegal, Null)
ENDFUNC
*==================================================================

*==================================================================
*-Creado por Diego Piña
Function i_CambiarEstadoEmitidoXML(lxFac, lxTag, lcEstado)
*-Se le manda un xml con las facturas y se le cambia el estado que tenga al que dice el parámetro.
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - ----------------------------------------------
	If Not This.procejecutar( "CambiarEstadoXml", lxFac,lxTag, lcEstado)
		This.Err.setnew( 181, 'No se pudo cambiar el estado de la Factura')
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc
*=========================================================================================================
*-Creado por Diego Piña
Function i_RPTListarAprobadas(lnIdEmpresa,lnIdRegion,lnIdb, lcTipo, lcLetra,lcEstado,lcOrigen)
* Para Reportes, retorna un xml
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - ----------------------------------------------
	If This.ProcListarEx("RPTListarAprobadas",lnIdEmpresa,lnIdRegion, lnidb, lcTipo, lcLetra,lcEstado,lcOrigen)
		Return This.Res.Save()
	EndIf
	Return .Null.
ENDFUNC
*===================================================================
Function InsertarFacturaOn(lnIdEmpresa,lnIdRegion,lcXmlCuota)
	
	
	*--Servicio que me sirve para poder Facturar las cuotas ON 
	Local loRS As ADODB.RecordSet
	Local loRsFijo As ADODB.RecordSet
	Local loRsMotTotal As ADODB.RecordSet
	LOCAL LORSTOTALFIJO, LORSTOTALVAR, LORSMOT, LORSDOC, LORSIVA, LORESSS
	Local loRes
	Local lnIdp , lnDivision ,lnIdb
	Local ldFhImpContable 
	Local lnNroCAI, ldFhVtoCAI, lcEmision
	LOCAL lnIdbAdmON
	Local LNIDBADM, LCXMLCUOTAS, LNPREFIJO, LCXMLCLIENTE, LNSUMATOTAL, LNSUMATOTALB, LNIDEMPORIGEN, LNIDTIPOCOMPDET
	LOCAL LNTOTALFACTURADO, LNIVAEXENTO, LNCP, LNIVA, LNIMPINT, LNCUENTA, LNSUBCUENTA, LCXML, LCRESULT, LCRET

	
	This.GenerarCursorAlicuota(1)

	* Paso el Xml a cursor 
	loRes= This.Global.GetResource()
	loRes.DefaultTableType = "C"
	loRes.SetTableDef(0, , , "CuotasPendientes", ;
			"IdEmpresa I, IdRegion I, FhVigencia D, FhDesde D, FhCuota D, IdCuota I, Importe Y, "	;
			+ "Nro I, IdTipoOn I, IdMoneda I, DescMoneda C(50), ValorConv Y, "		;
			+ "idMotivo I, DescMotivo C(50), DescTipoON C(50), "		;
			+ "IdCuenta I, IdON I, Estado C(1), TS C(24), IdSubCuenta I,"	;
			+ "Procesado I, ConfPrevEmi C(1), IdbAdmin I, IdMaterializa I," ;
			+ "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I, " ; 
			+ "Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10), idPeriodo I , DescripAcuerdo C(254)" )
	loRes.SetTableDef(1, , , "CuotasPendientesDet", "IdON I, IdCuota I, IdImp I, Importe Y" )
	loRes.Load(lcXmlCuota) 
	loRes.reset() 

	*--Ver esto que lo que tengo que hacer!!!!
	If This.IsOk 
		If Used("CuotasPendientes")
			Select CuotasPendientes
			*--Obtango los Parametros que quieron
			
			lnIdp          = CuotasPendientes.Idp
			lnDivision	   = CuotasPendientes.Division 		
			
			
				*--Sebas 29/11/2005	
			
&&				lnIdb 		   = CuotasPendientes.IdbAdmin 		
&&				lnIdbAdm	   = CuotasPendientes.IdbAdmin		
		
			lnIdbAdm =  This.ObtenerAdminReg(CuotasPendientes.IdEmpresa,CuotasPendientes.IdRegion)	
			lnIdb = lnIdbAdm 		
		
		
			Select idon, idcuota, ts from CuotasPendientes into cursor CuotaXML
			
			With loRes
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.AddCursor("CuotaXML")
				lcXmlCuotas = .Save()
				.Reset()
			EndWith
			If Used("CuotaXML")
				USE In CuotaXML
			EndIf		
		Endif
	EndIf			

	If This.IsOk 
		If Used("CuotasPendientesDet")
			Select CuotasPendientesDet
			Index On idimp Tag Ppal 
		Endif
	endif
	
	

	If This.IsOk
		This.idB = lnIdbAdm
		This.idtipoCOMP = 5
		ForzarSubEnt = "ComproTerTotal,ComproTerDoc,ComproTerMotivo,Comprotertotalcont,ComprobaterTotalIVA,ComproTerTotalSS"
		This.PrepararSubEnt()	
		This.NuevoCompleto()
	Endif
	
	
	If This.IsOk
		loRS 		  = This.Res.GetRS(This.NomTabla)
		loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")
		loRsTotalVar  = This.Res.GetRS("ComproTerTotalVar")
		loRsMot       = This.Res.GetRS("ComproTerMotivo")
		loRsMotTotal  = This.Res.GetRs("Comprotertotalcont")
		loRsDoc		  = This.Res.GetRs("ComproTerDoc")	
		loRsIva       = This.Res.GetRs("ComprobaterTotalIVA")
		loResSS		  = This.Res.GetRs("ComproTerTotalSS")
		
	Endif




	If This.IsOk	  
		lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm)
	Endif


	

	*--Empiezo a pasar todo los datos al Rs
	If This.IsOk
		loRS.Fields("IdTipoComp").Value = 5
		
		loRS.Fields("IdEmpresa").Value = lnIdEmpresa
		loRS.Fields("IdRegion").Value = lnIdRegion
		loRS.Fields("Idb").Value = lnIdbAdm 
		loRS.Fields("Emision").Value 	= "A"
		loRS.Fields("Estado").Value 	= "X" &&&ESTADO_FACTER_GENERADA
		loRS.Fields("Origen").Value 	= "N"
		loRS.Fields("Prefijo").Value = lnPrefijo
		*--loRS.Fields("FhImpContable").Value = Date()
		loRS.Fields("FhGeneracion").Value = Date()
		loRS.Fields("Responsable").Value = ""
			
		*--Datos del Proveedor 
		loRS.Fields("Idp").Value = lnIdp 
		loRS.Fields("Division").Value = lnDivision


		*--Datos de la On
		loRS.Fields("Observaciones").Value = left("Numero de On:" + Str(CuotasPendientes.Nro) + Chr(10) + chr(13) + Alltrim(CuotasPendientes.DescripAcuerdo),254) 


	
		loRs.Fields("TipoCobro") =  "T"
		loRs.Fields("tipoCancel") = "P"

	Endif
	
	If This.IsOk
		ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
	Endif

	If This.IsOk
		loRS.Fields("FhImpContable").Value	= ldFhImpContable
	Endif
	





	*--Validaro errores el los load 03/10/05
	If This.IsOk
		*--LLamo al servicio que me trae los datos del cliente (idp - Division) provisiorio que devuelva el XML
		lcXmlCliente = This.InvocarOtraAPP( , "MNC", "Cliente", "ListarDatosFacServxDatosProv", lnIdp , lnDivision , lnIdEmpresa ,lnIdRegion)
	Endif
	
	
	If This.IsOk
		With loRes
			.DefaultTableType = "C"
			.ReqFormats = "TS.ATT"
			.SetTableDef(0, , , "Clientes", ;
			 "IdCliente I, NroCliente I, Nombre C(40) , IdTipoPersona I, " +;
      		"IdTipoDoc I, DocDescrip C(30), NroDocumento N(20), NroCai I , FhVtoCai D," +;
      		"Calle C(100), Nro  C(10), Dto C(15), Piso C(5), IdOrden I, Pais C(50), Provincia C(30), " +;
      		"Municipio c(50), Localidad C(30), TelCompleto C(97), CondIVA c(50), IdValor I , idSucursal I") 

		
			.Load(lcXmlCliente)
			.Reset()
		EndWith
		If This.IsOk
			
			If Reccount("Clientes") > 0
				This.PasarDatosClienteOn(@loRs)	

		*--Sebas 29/11
		*--		loRs.Fields("NroCaiEmp").value      = Iif(Empty(Clientes.NroCai),Null,Clientes.NroCai)
		*--		loRs.Fields("FhVtoCaiEmp").value	= Iif(Empty(Clientes.FhVtoCai),Null,Clientes.FhVtoCai)

			Else
				This.Err.SetNew(-10,"Cliente Proveedor Inexistente" )	
			EndIf
		Endif
		*--Paso los datos del cliente
	Endif
		
	*--Sebas: Tipo de Factura
	If This.IsOk
		IF Clientes.IdValor <> 0 		
			loRs.Fields("idTipoCompDet").Value = Iif(Clientes.IdValor = 4 ,47,48)		
		ELSE
			This.Err.SetNew(-10,"Condición de IVA del cliente indefinida." )
		ENDIF
	ENDIF
	
	If This.IsOk 
		This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, loRs.Fields("idTipoCompDet").Value  , Date(), @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		If This.IsOk
			loRs.Fields("NroCaiEmp").Value			= lnNroCai
			loRs.Fields("FhVtoCaiEmp").Value		= ldFhVtoCai
			*--loRs.Fields("EmisionEmp").Value		= lcEmision
		EndIf
		
	EndIf




	*-- Sebas 29/11
	If This.IsOk
		This.PasarDatosDocAsocOn(@loRsDoc,lnIdbAdm)
	Endif	
		

	Local lnImpIva


	If This.Isok
		*--Calculo el Iva que (un total y el 10.5)
		This.CalcularIvaCuota(@loRsTotalFijo ,@loRsIva)	
		lnImpIva      =  loRsTotalFijo.Fields("IVAImp").Value
	Endif
	
	
	
	
	Local lcXmlValoriza ,lnIdcli,lnCondIvaCli,lnIdServicio,lnCFacSImp,lnIdEmpresa,lnIdRegion
	
	If This.IsOk
		lnIdcli       =  Clientes.IdCliente 
		lnCondIvaCli  =  Clientes.IdValor
		lnIdServicio  =  CuotasPendientes.IdMotivo   
		lnCFacSImp    =  CuotasPendientes.Importe
		lnIdEmpresa   =  CuotasPendientes.IdEmpresa
		lnIdRegion    =  CuotasPendientes.IdRegion 
	Endif
	
	If This.IsOk
		Create Cursor ConceptosVar(IdConcepto I, Importe Y)	
		With This.CrearNuevaEnt("ValorizaFacturaTercero")
			 	lcXmlValoriza  = .i_ValorizarON(lnIdcli,lnCondIvaCli,lnIdServicio,lnCFacSImp,lnIdEmpresa,lnIdRegion,lnIdb, lnImpIva)
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.value)
				Endif
		EndWith
	Endif
	
	
	
	If This.IsOk
		*--Subo los datos al Res
		With loRes
			.DefaultTableType = "C"
			.ReqFormats = "TS.ATT"
			.SetTableDef(1, , , "ConceptosVar", "IdConcepto I, Importe Y")
			.Load(lcXmlValoriza )
			.Reset()
			If !.Isok
				This.Err.SetFrom(.Err, .Err.value)
			Endif
		EndWith
	Endif
	
	
	Local lnMontoVar
	lnMontoVar = 0.0000
	
	If This.IsOk
		Select ConceptosVar
		Scan
			loRsTotalVar.AddNew()
		*--	loRsTotalVar.Fields("Idb").value =  lnIdb
		*--	loRsTotalVar.Fields("IdTipoComp").value  =  This.idtipoCOMP
			loRsTotalVar.Fields("IdConcepto").value  =  ConceptosVar.IdConcepto
			loRsTotalVar.Fields("Importe").value     =  ConceptosVar.Importe 
			loRsTotalVar.Fields("ImporteBase").value =  ConceptosVar.Importe  
			lnMontoVar = lnMontoVar + ConceptosVar.Importe 
		EndScan
	Endif
	

	If Used("ConceptosVar") 
		Use In ConceptosVar
	Endif
	If Used("ConceptosFijos") 
		Use In ConceptosFijos
	Endif
	
	*===================================================	
	*==VER BIEN ESTO
	*===================================================
		
	
	
	
	If This.IsOk
		Select CuotasPendientes
		Go top
	
	
		loRsTotalFijo.Fields("CFactSImpImp").Value = CuotasPendientes.Importe
		loRsTotalFijo.Fields("CFactImp").Value = CuotasPendientes.Importe
		loRsTotalFijo.Fields("totalimp").Value = loRsTotalFijo.Fields("CFactSImpImp").Value + loRsTotalFijo.Fields("IVAImp").Value + lnMontoVar 
		loRsTotalFijo.Fields("CBrutoImp").Value = CuotasPendientes.Importe
		loRsTotalFijo.Fields("CPrecioImp").Value   = CuotasPendientes.Importe
		loRsTotalFijo.Fields("CNetoImp").Value  = CuotasPendientes.Importe
		loRsTotalFijo.Fields("RecImp").Value = 0.00 
		loRsTotalFijo.Fields("RecFinImp").Value = 0.00
		loRsTotalFijo.Fields("OtrosGastosImp").Value = 0.00
		loRsTotalFijo.Fields("DtoCajaImp").Value = 0.00 
		loRsTotalFijo.Fields("impintimp").Value = 0.00
	
	
		loRs.Fields("MontoOriginal").Value = loRsTotalFijo.Fields("totalimp").Value
		loRs.Fields("MontoPendiente").Value = loRsTotalFijo.Fields("totalimp").Value
	
		*====================================================
		*===Cargo el Motivo
		*=====
	

		loRsMot.AddNew()
		loRsMot.Fields("idb").value         = loRs.Fields("idb").value
		loRsMot.Fields("idtipocomp").value  = loRs.Fields("idTipocomp").value 
		loRsMot.Fields("idcuenta").value    = CuotasPendientes.idCuenta

		loRsMot.Fields("idcuenta").value    = CuotasPendientes.idCuenta
		loRsMot.Fields("idsubcuenta").value = CuotasPendientes.idSubCuenta
		loRsMot.Fields("idmotivo").value    = CuotasPendientes.idMotivo  

		loRsMotTotal.AddNew()
		loRsMotTotal.Fields("idb").value         = loRs.Fields("idb").value
		loRsMotTotal.Fields("idtipocomp").value  = loRs.Fields("idTipocomp").value 
		
		*--Sebas 29/11
		loRsMotTotal.Fields("idbcontable").Value = CuotasPendientes.IdbAdmin
		
		loRsMotTotal.Fields("importe").Value 	 = CuotasPendientes.Importe
		loRsMotTotal.Fields("importebase").Value = CuotasPendientes.Importe
		
		
		*====================================================
		*===Cargo el Sector/Seccion
		*====================================================
		lnSumaTotal		= CuotasPendientes.Importe
		lnSumaTotalB	= CuotasPendientes.Importe * CuotasPendientes.ValorConv
		If Empty(CuotasPendientes.IdSubCuenta) or IsNull(CuotasPendientes.IdSubCuenta)
			loResSS.AddNew
			loResSS.Fields("IdTipoComp").Value 		= loRs.Fields("idTipocomp").value 
			loResSS.Fields("Idb").Value 			= loRs.Fields("idb").value
			loResSS.Fields("SS").Value 				= Int(Val(CuotasPendientes.Sector + CuotasPendientes.Seccion)) 
			loResSS.Fields("Importe").Value 		= Round(lnSumaTotal,  REDONDEO_TOTAL ) 
			loResSS.Fields("ImporteBase").Value 	= Round(lnSumaTotalB, REDONDEO_TOTAL ) 
			
		ENDIF
		
		
	Endif 		
		
	
	*========================================
	*--LLamo al servicio de valorizacion
	*--lleno los cursores de valorizacion
	*========================================

	*-- tomo algunos datos y cargo otros
	If This.IsOk And loRS.RecordCount > 0 then
	
		loRS.Fields("MontoPendiente").Value        = loRsTotalFijo.Fields("totalimp").Value
		loRS.Fields("MontoOriginal").Value 	       = loRsTotalFijo.Fields("totalimp").Value
		loRsTotalFijo.Fields("totalimpBase").Value = loRsTotalFijo.Fields("totalimp").Value
	
		loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = loRsTotalFijo.Fields("CBrutoImp").Value
		loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = loRsTotalFijo.Fields("CPrecioImp").Value
		loRsTotalFijo.Fields("CFactImpBase").Value 		 = loRsTotalFijo.Fields("CFactImp").Value
		loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = loRsTotalFijo.Fields("CFactSImpImp").Value
		loRsTotalFijo.Fields("CNetoImpBase").Value 		 = loRsTotalFijo.Fields("CNetoImp").Value 
		loRsTotalFijo.Fields("RecImpBase").Value 		 = loRsTotalFijo.Fields("RecImp").Value 
		loRsTotalFijo.Fields("RecFinImpBase").Value 	 = loRsTotalFijo.Fields("RecFinImp").Value
		loRsTotalFijo.Fields("OtrosGastosImpBase").Value = loRsTotalFijo.Fields("OtrosGastosImp").Value
		loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = loRsTotalFijo.Fields("DtoCajaImp").Value
		loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = loRsTotalFijo.Fields("IVAExentoImp").Value
		loRsTotalFijo.fields("ImpIntImpBase").value		 = loRsTotalFijo.fields("ImpIntImp").value

	Endif



	*=======Armo el Asiento

	If This.IsOk
		lnIdEmpOrigen     = loRs.Fields("IdEmpresa").Value
		lnIdTipoCompDet   = loRs.Fields("idTipoCompDet").Value 
		lnTotalFacturado  = loRsTotalFijo.Fields("totalimpbase").Value
		lnIVAExento       = loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnCP              = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
		lnIva             = loRsTotalFijo.Fields("ivaimpbase").Value
		lnImpInt          = loRsTotalFijo.Fields("impintimp").Value
		lnCuenta          = loRsMot.Fields("idCuenta").value
		lnSubCuenta       = loRsMot.Fields("idSubCuenta").value
		lnIdbAdmON		  = CuotasPendientes.IdbAdmin
		
	
	Endif



	If This.IsOk And !Empty(This.CampoIdInterno)
		This.ObtieneyReemplazaIdInterno()
	Endif
		
	

	*--Solamente las de Disco Salen Aprobadas , las de Ekono se aprueban por la Pantalla de Impreción	
	This.CodigoPais ="ARG"	
	
	Local lcXmlAsiento 
	lcXmlAsiento =""
		
	If This.IsOk
	*!* Modificado el 21/06/2007 para agregar empresa Jumbo.		
		If lnIdEmpresa = 1 ; &&&DISCO
			or lnIdEmpresa = 2 && Jumbo
			If This.IsOk
				lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen,lnIdb,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , "N", lnIdbAdmON)
			Endif

		
			*========Preparo la CtaCte Proveedor!!!!!
			If This.IsOK
				This.PrepararCtaCteON()	
			Endif
	
		Endif	
	Endif
	

	If This.IsOk And This.AutoGenerarMsgBts
		This.GenerarMsgBtsFromTables(lcXml, "Upsert", "I")
	Endif

	If This.IsOk And This.UsaManliba
		This.PrepGuardarMan(betipovalinse)
		If This.IsOk
			This.InsertarTMP()
		Endif
	Endif

	If This.IsOk And !Empty(This.CampoIdInterno)
		This.Res.ReqFormats     = 'DS.ADO'
		This.Res.ReqFormatsUpda = 'UP.ADO'

		*!* Modificado el 21/06/2007 para agregar empresa Jumbo.			
		If lnIdEmpresa = 1 ; && Disco
			or lnIdEmpresa = 2 && Jumbo
 			lcXml = This.Res.Save(This.NomEntidad,"CtaCte")
		Else
			lcXml = This.Res.Save(This.NomEntidad)
		Endif
	Endif


	Select CuotasPendientes
	
*-- invoca al componente transaccional y retorna
	If This.IsOk
		lcResult = This.InvocarT("t_InsertarON", lcXml, lcXmlAsiento , CuotasPendientes.idON, CuotasPendientes.IdCuota, "S", CuotasPendientes.TS)
	Endif

	If This.IsOk
		lcRet = Alltrim(Str(This.idinterno))
	Endif

	If This.UsaManliba
		This.EliminarTMP()
	Endif


	If Used("CuotasPendientes")
		Use In CuotasPendientes
	Endif


	If Used("CuotasPendientesDet")
		Use In CuotasPendientesDet
	Endif


	If Used("Clientes")
		Use In Clientes
	Endif


	loRS 			= Null
	loRsFijo 		= Null
	loRsTotalFijo 	= Null
	loRsTotalVar 	= Null
	loRsMot       	= Null
	loRsMotTotal  	= Null
	LoRsDoc		  	= Null
	loRsIva       	= Null
	loResSS			= Null


	Return Iif(This.IsOk, lcResult , Null)
Endfunc




*===================================================================
Function PrepararCtaCteON()
*===================================================================
		Local lcXmlCtaCte 
		Local loRsCab as adodb.recordset, loRsCtaCte as adodb.recordset
		Local loRsCabTot as adodb.recordset, loRes 
		Local lnCC, lcCC, lnIdNro

		
		
		If This.IsOk
			loRsCab = This.Res.GetRs(This.NomTabla)
			loRsCabTot = This.Res.GetRs('ComproTerTotalfijo')
		Endif

		If This.IsOk
			This.InvocarOtraApp( This.Res, "MNL", "CC", "LeerxIdb", loRsCab.Fields("Idb").Value)
			If This.IsOk
				With This.Res.GetRs("CC")
					If .RecordCount > 0
						lnCC = .Fields("CC").Value
					Else
						This.Err.SetNew( 180, "No se puede obtener el CC" )
					Endif
				EndWith
			Endif
		EndIf



		
		If This.isOk
			With This.CrearNuevaEnt('CtaCte')
				
				lcXmlCtaCte = .i_CrearCursores()			
				
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
				
				If This.IsOk
					lnIdNro = .ObtenerIdInterno()
			
					*--26/11 
					If Not .IsOk
						This.Err.SetFrom( .Err )
					EndIf
							
				EndIf
			EndWith
		EndIf	
			
			

		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)
			loRsCtaCte = This.Res.GetRs("CtaCte")	
			With loRsCtaCte
				.AddNew
				.Fields("IdNro").value			= lnIdNro
				.Fields("IdEmpresa").value		= loRsCab.Fields("IdEmpresa").Value 
				.Fields("IdRegion").value 		= loRsCab.Fields("IdRegion").Value 
				.Fields("IdP").value 			= loRsCab.Fields("IdP").Value 
				.Fields("Division").value 		= loRsCab.Fields("Division").Value 
				.Fields("Estado").value 		= "A"
				.Fields("CC").value 			= lnCC
											
				*--Ver---
				.Fields("IdTipoCompInt").value 	= loRsCab.Fields("idtipocomp").Value  
				.Fields("IdbCompInt").value 	= loRsCab.Fields("Idb").Value 
				.Fields("IdMovInt").value 		= loRsCab.Fields("IdFact").Value 
				.Fields("FhGener").value 		= loRsCab.Fields("FhGeneracion").Value 
				.Fields("IdTipoCompExt").value 	= loRsCab.Fields("IdTipoCompDet").Value 

&&				.Fields("NroCompExt").value 	= loRsCab.Fields("nrofactura").Value

				.Fields("NroCompExt").value 	= PADL(ALLTRIM(lorscab.Fields("Prefijo").Value),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(STR(loRsCab.Fields("nrofactura").Value)), 8, "0" )

				.Fields("FhVto").value 			= loRsCab.Fields("FhGeneracion").Value 
				.Fields("FhImpCont").value 		= loRsCab.Fields("FhImpContable").Value 
				
				*--Ver el tema de las monedas
				
				.Fields("Moneda").value 		= 1
				.Fields("CoefMoneda").value 	= 1 &&--loRsCab.Fields("ValorConv").Value
			
				*--ver como lo tengo que pasar si como negativo o no 
				.Fields("MontoMonedaOrigen").value = loRsCabTot.Fields("TotalImp").Value 
				.Fields("MontoActual").value 	   = loRsCabTot.Fields("TotalImp").Value 
				.Fields("MontoNeto").value 		   = loRsCabTot.Fields("CFactSimpImp").Value 
				.Fields("Impuestos").value 		   = loRsCabTot.Fields("TotalImp").Value - loRsCabTot.Fields("CFactSimpImp").Value
				.Fields("MontoBruto").value 	   = loRsCabTot.Fields("TotalImp").Value 

				
			EndWith
		Endif


		
		loRsCab 	= null
		loRsCtaCte 	= null
		loRsCabTot 	= null
		
		Return Iif(This.IsOk,"", null)


Endfunc
*===================================================================
Function CalcularIvaCuota( loRsTotalFijo ,loRsIva  )
	*--Calculo el Iva 21 y el 10,5
	*--Devulvo el el total y el 10,5
	
	Local lnIva , lnIvaB 
	Local lnIdImp , lnPorcIVA
	Local LNIDIMPANT, LNSUMAIMPORTE, LNSUMAIMPORTEB
	
	
	Select CuotasPendientes
	Go Top 
	
	IF This.isok
	
		Select CuotasPendientesDet
		Go top
		lnIVA = 0
		lnIVAB = 0
		
		IF RECCOUNT("CuotasPendientesDet") = 0
			This.ObtenerIvaCompras(@lnIdImp, @lnPorcIVA) 
			INSERT INTO CuotasPendientesDet (IdON, IdCuota, IdImp, Importe) ;
			VALUES (CuotasPendientes.IdOn, CuotasPendientes.IdCuota, lnIdImp, ;
			CuotasPendientes.Importe)
		endif
			
		
			
		
		Do While Not Eof()
	
		lnidImpant = CuotasPendientesDet.idimp
	
	
		Select alicuotas
		
			Set Filter to  alicuotas.idimp = lnidImpant
			GO top
				
				lnPorcIVA = alicuotas.alicuota 
				Select CuotasPendientesDet

				lnSumaImporte = 0
				lnSumaImporteB = 0
				Do While (Not Eof()) And (CuotasPendientesDet.idImp = lnidimpant) 
					lnSumaImporte  = lnSumaImporte + CuotasPendientesDet.Importe 
					lnSumaImporteB = lnSumaImporteB + CuotasPendientesDet.Importe * CuotasPendientes.ValorConv  
					Skip 1 in CuotasPendientesDet
				Enddo
					If Not Empty(lnSumaImporteB)
						loRsIVA.AddNew()
					
						loRsIVA.Fields("IdImp").Value 			= lnidImpant
						loRsIVA.Fields("Importe").Value 		= Round(lnSumaImporte, REDONDEO_TOTAL )
						loRsIVA.Fields("ImporteBase").Value 	= Round(lnSumaImporteB, REDONDEO_TOTAL )
						
						
						loRsIVA.Fields("IVA").Value 			= Round(lnSumaImporte * lnporcIVA / 100, REDONDEO_TOTAL )
						loRsIVA.Fields("IVABase").Value 		= Round(lnSumaImporteB * lnporcIVA / 100, REDONDEO_TOTAL )
						
						*--Totalizo los Ivas
						lnIva		= lnIVA + Round(lnSumaImporte * lnporcIVA / 100, REDONDEO_TOTAL)
						lnIvaB		= lnIVAB + Round(lnSumaImporteB * lnporcIVA / 100, REDONDEO_TOTAL)
										
					Endif
				EndDo
			
				
				*--Ver el Iva Exento 
				loRsTotalFijo.Addnew()
				loRsTotalFijo.Fields("IVAImp").Value = lnIva
				loRsTotalFijo.Fields("IVAExentoImp").Value = 0
				loRsTotalFijo.Fields("IVAImpBase").Value = lnIvaB
			
			endif
	
	
			If Used("alicuotas")
				Use In alicuotas
			Endif
	
	
	
	Return This.IsOk
EndFunc
*===================================================================
Function GenerarCursorAlicuota(lnidImpTipo)
*===================================================================
		Local lcXmlAlicuotas

		lcXmlAlicuotas = This.InvocarOtraAPP(, "MNI", "Impuestos", "ListarAlicuotas", lnidImpTipo)
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.SetTableDef(0, , , "Alicuotas", "IdImp I, Alicuota n(15,2)") 
				.Load(lcXmlAlicuotas)
			Endwith
		Endif
		Index On IdImp Tag Ppal
		lcXmlAlicuotas = Null

		Return This.IsOk
	Endfunc
*===================================================================	
Function ObtenerIvaCompras(lnIdImp, lnPorcIVA)
*===================================================================
	Local lcValor
		
	With This.CrearNuevaEnt("ParametrosImp")
		lcValor = .ObtenerIvaCompras() 
		If .IsOk
			lnIdImp = VAL(SUBSTR(lcValor,1,2))
			lnPorcIVA = VAL(SUBSTR(lcValor,3,4))/100
		else
			This.Err.Setfrom( .err, .err.value )
		EndIf
	EndWith
		
	Return Iif(This.IsOk, '', Null)
EndFunc




*=================================================================== 
Function PasarDatosClienteOn(loRs)
*=================================================================== 
		*--Ver
		loRS.Fields("IdCliente").value  = Clientes.IdCliente                                         
		loRS.Fields("IdSucursal").value = Clientes.IdSucursal                          
		loRS.Fields("Nombre").value     = Alltrim(Clientes.Nombre) 
		loRS.Fields("Calle").value      = Alltrim(Clientes.Calle)                                             
		loRS.Fields("Nro").value        = Clientes.Nro                                          
		loRS.Fields("Piso").value       = Clientes.Piso
		loRS.Fields("Dto").value        = Clientes.Dto                                       
		loRS.Fields("IdOrden").value    = Clientes.IdOrden                                             
		loRS.Fields("IdTipoDoc").value  = Clientes.IdTipoDoc 
		loRS.Fields("NroDocumento").value = Clientes.NroDocumento                          

EndFunc

*===================================================================
*===================================================================
*===================================================================
Function PasarDatosDocAsocOn(loRsDoc,lnIdb)
Local lnIdb
Select CuotasPendientes
Go top

*--lnIdb = CuotasPendientes.IdbAdmin

	If Used("CuotasPendientes")
		If Reccount("CuotasPendientes") > 0
			Select CuotasPendientes
			Scan
				loRsDoc.AddNew()
				With loRsDoc
					.Fields("IdTipoCompDoc") = 30
					.Fields("IdbDoc")	= lnIdb 
					.Fields("IdMovDoc") = CuotasPendientes.idOn
					.Fields("idcuotadoc") = CuotasPendientes.idCuota
				EndWith
			EndScan
		Endif
	Endif

Endfunc
*=================================================================== 
Function t_InsertarOn(lcXml, lcXmlAsiento,lnIdOn, lnIdCuota, lcEstado, lcTs)
*===================================================================
* Inserta la entidad cuyos datos (no updategram) se especifican
* (uno o más registros)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
	Local lcXmlStockN
	Local lcRet
	LOCAL lcRetorno 
	Local LCXMLCTACTE


	*--Aca tendriamos que llamar para actuzilzar el estado
	
	This.InvocarOtraApp( , "COM", "ONCabe", "CambiarEstado", lnIdOn, lnIdCuota, lcEstado, lcTs) 
	

	lcRet = Null

*-- prepara datos y subentidades
	
	ForzarSubEnt = "ComproTerTotal,ComproTerDoc , ComproTerMotivo , Comprotertotalcont , ComprobaterTotalIVA"

	
	If This.XmlToRes(lcXml)
		This.PrepararSubEnt()
	Endif

*-- revalida
	If This.IsOk
		This.revalidar(betipovalinse)
	Endif




*-- Obtengo y grabo el número legal (NroFactura)
	With This.Res.GetRS(This.NomTabla)

		If .RecordCount > 0

			If .Fields("IdEmpresa").value = 1

				lnIdTipoCompDet 	= .Fields("IdTipoCompDet").Value
				lnPrefijo			= .Fields("Prefijo").Value
				If Not Empty(lnPrefijo)
					lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
				Endif
				If This.IsOk
					.Fields("NroFactura").Value	= lnNumLegal
				Endif
			Endif
		Endif
		
	Endwith

	*-- realiza la accion
	If This.IsOk
*-- Según grabe en Manliba, llama a dos métodos diferentes.
		If This.UsaManliba
			lcRet = This.insertarreal()
			If This.IsOk
				This.postinsertarreal()
			Endif
		ELSE
			
			lcRet = This.insertar()
		Endif
	Endif


*-- grabo el asiento
	If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
		With This.CrearNuevaEnt("ASCAsiento")
			.InsertarAsientos(lcXmlAsiento)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endwith
	Endif



	If This.IsOk
		If This.Res.IsTable("CtaCte")
			Local loRsCtaCte
				*--Actualizo si es que corresponde
				If This.IsOk
					loRsCtaCte = this.res.getrs("CtaCte")	
					loRsCtaCte.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )
					
					lcXmlCtaCte = This.Res.Save("CtaCte")	
		
					*--Inserto en la CtaCte	
					If This.isOk
						With This.CrearNuevaEnt('CtaCte')
							.i_Insertar(lcXmlCtaCte)
							If Not.IsOk
								This.Err.SetFrom(.Err)
							Endif
						EndWith
					Endif
				Endif
			loRsCtaCte = Null
		Endif
	ENDIF

	lcRetorno =" "
	IF !EMPTY(lnNumLegal)
		lcRetorno = ALLTRIM(lnPrefijo) + "-" + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )
	ENDIF
	
	Return IIF(This.IsOk , lcRetorno , NUll)
Endfunc

*===================================================================
*===================================================================
*- Servicio para generar la contabilidad de las facturas de ON al imprimirse, por Diego Piña 13/10/2005
**===================================================================
Function i_ContabilidadFactPreImp (lnIdTipoComp, lnIdb, lnIdFact, lnNroFactura, lnContador)
	Local loRsTotalFijo, loRsTotalVar 
	Local lnTotalFacturado, lnIVAExento, lnCP, lnIva, lnIdEmpOrigen, lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta, lnIdRegionOrigen 
	Local lcTipo, LNIDBADM, LCXMLASIENTO, LCXML,LCRET
	Local LORS,LORSVAR,LORSMOT,LORSFIJO,LORSSS
	
	*--Traigo los datos de la valorizacion
	This.i_LeerCompleto(lnIdTipoComp, lnIdb, lnIdFact)

	
	This.CodigoPais = "ARG"
	
	If This.IsOk
		loRS 			= This.Res.GetRS(This.NomTabla)
		loRsVar 	 	= This.Res.GetRS("ComproTerArtiVar")
		loRsTotalFijo	= This.Res.GetRS("ComproTerTotalFijo")
		loRsTotalVar	= This.Res.GetRS("ComproTerTotalVar")
		loRsMot			= This.Res.GetRS("ComproTerMotivo")
	Endif
			
	*====Parámetros para el asiento
	If This.IsOk
		lnIdEmpOrigen		= loRs.Fields("IdEmpresa").Value
		lnIdRegionOrigen	= loRs.Fields("IdRegion").Value
		lnIdTipoCompDet		= loRs.Fields("idTipoCompDet").Value 
		lcOrigen            = loRs.Fields("Origen").Value     	
		lnTotalFacturado	= loRsTotalFijo.Fields("totalimpbase").Value
		lnIVAExento			= loRsTotalFijo.Fields("ivaexentoimpbase").Value
		lnCP				= loRsTotalFijo.Fields("cfactsimpimpbase").Value 
		lnIva				= loRsTotalFijo.Fields("ivaimpbase").Value
		lnImpInt			= loRsTotalFijo.Fields("impintimp").Value
		lnCuenta			= loRsMot.Fields("idCuenta").value
		lnSubCuenta			= loRsMot.Fields("idSubCuenta").value
	ENDIF
	
	loRS.Fields("NroFactura").Value = lnNroFactura
	
	*-- Traigo el idb de la administración
	If This.IsOk
		lnIdbAdm = This.ObtenerAdminReg(lnIdEmpOrigen, lnIdRegionOrigen)
	ENDIF
	
	This.IdTipoComp = lors.fields("idtipocomp").value
	This.IdInterno  = lors.Fields("idfact").value	
	
	If This.IsOk
		lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen, lnIdbAdm, lnIdTipoCompDet, lnTotalFacturado, ;
														lnIVAExento, lnCP, lnIva , lnCuenta , lnImpInt, lnSubCuenta , lcOrigen )
	Endif
	
	
	*====Preparo la CtaCte Proveedor!!!!!
	If This.IsOK
		If lcOrigen = "N"
			This.PrepararCtaCteON()	
		Else
			This.PrepararCtaCteCli()
		Endif
	Endif
	
	*-- Levanta el Res modificado y vuelve a realizar el SAVE...
	If This.IsOk And !Empty(This.CampoIdInterno)
		This.Res.ReqFormats     = 'DS.ADO'
		This.Res.ReqFormatsUpda = 'UP.ADO'
		If lcOrigen = "N"
			lcXml = This.Res.Save(This.NomEntidad, "CtaCte")
		Else
			lcXml = This.Res.Save(This.NomEntidad, "CtaCteCliente")
		Endif
	Endif
			
	If This.IsOk
		lcRet = This.InvocarT("T_ContabilidadFactPreImp", lcXml,lcXmlAsiento, lnNroFactura, lnContador ,lcOrigen)
	Endif

	loRsTotalFijo	= Null
	loRsTotalVar	= Null
	loRsMot		= Null
	loRS 		= Null
	loRsVar		= Null
	loRsFijo 		= Null
	loRsVar 		= Null
	loRsSS 		= Null
	

	Return Iif(This.IsOk, lcRet, Null)

EndFunc
*==================================================================
*==================================================================
Function T_ContabilidadFactPreImp (lcXml, lcXmlAsiento, lnNroFactura, lnContador ,lcOrigen)
	Local lnPrefijo, lnIdTipoCompDet, lnIdB, lnNumLegal
	Local lcRet, lcRes
	Local loRSCabecera
	Local LCLETRA, LCXMLCTACTE, LORSCTACTECLI

	lcRet = Null

	*-- prepara datos y subentidades
*	ForzarSubEnt = "ComproTerTotal, ComproTerDoc, ComproTerMotivo, Comprotertotalcont"
*	ForzarSubEnt = "ContadorLegal"
	
*	If This.XmlToRes(lcXml)
*		This.PrepararSubEnt()
*	Endif	

*!*		lcRes = createobject('CRES')
*!*		lcRes.ReqFormats = 'DS.ADO'
*!*		lcRes.DefaultTableType = 'R'
*!*		lcRes.Load(lcXml) 
*!*			

*--	ForzarSubEnt = "ComproTerTotal,ComproTerDoc , ComproTerMotivo , Comprotertotalcont"
	
	If This.XmlToRes(lcXml)
*--		This.PrepararSubEnt()
	Endif

	loRSCabecera = this.Res.GetRS("ComprobaTer") && Cabecera

	IF loRSCabecera.RecordCount > 0
		lnPrefijo = loRSCabecera.Fields("Prefijo").Value
		lnIdTipoCompDet = loRSCabecera.Fields("IdTipoCompDet").Value
		lnIdB = loRSCabecera.Fields("Idb").Value
	ENDIF
	
	
	*-- Fijarse en notas que hace
	IF this.isok
		*--Diego Piña: Se obtiene el nro legal a través de la letra y no por tipocompdet
		IF lnIdTipoCompDet = 47
			lcLetra = 'D' && Factura A		
		ELSE
			IF lnIdTipoCompDet = 146 OR lnIdTipoCompDet = 149
				lcLetra = 'A' && Notas A
			ELSE
				IF lnIdTipoCompDet = 48
					lcLetra = 'E' && Factura B
				ELSE
					IF lnIdTipoCompDet = 147 OR lnIdTipoCompDet = 150
						lcLetra = 'B' && Notas B
					endif
				endif
			ENDIF
		endif
			
		lnNumLegal = This.ObtenerNumeroLegalLetra(lnPrefijo, lcLetra, .T., lorscabecera.recordcount)
	*--	lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .T., lorscabecera.recordcount)
	ENDIF 
	
	IF loRSCabecera.RecordCount > 0
		loRSCabecera.Fields("NroFactura").Value = lnNumLegal
	ENDIF
	
	If This.IsOk
		This.Modificar()
	Endif
	
	*-- Grabo el asiento
	If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
		With This.CrearNuevaEnt("ASCAsiento")
			.InsertarAsientos(lcXmlAsiento)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endwith
	Endif	
	
	If This.IsOk
		If lcOrigen ="N" 
			If this.Res.IsTable("CtaCte")
				Local loRsCtaCte
				*--Actualizo si es que corresponde
				If This.IsOk
					loRsCtaCte = this.Res.getrs("CtaCte")
					loRsCtaCte.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )

					lcXmlCtaCte = this.Res.Save("CtaCte")
					
					*--Inserto en la CtaCte
					If This.isOk
						With This.CrearNuevaEnt('CtaCte')
							.i_Insertar(lcXmlCtaCte)
							If Not.IsOk
								This.Err.SetFrom(.Err)
							ENDIF
						ENDWITH
					ENDIF
				ENDIF
				loRsCtaCte = Null
			ENDIF
		Else
			If this.Res.IsTable("CtaCteCliente")
				*--Actualizo si es que corresponde
				If This.IsOk
					loRsCtaCteCli = this.Res.getrs("CtaCteCliente")
					loRsCtaCteCli.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),this.lnCifraPrefijo,"0") + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )

					lcXmlCtaCte = this.Res.Save("CtaCteCliente")
					
					*--Inserto en la CtaCte
					If This.isOk
						With This.CrearNuevaEnt('CtaCteCliente')
							.i_Insertar(lcXmlCtaCte)
							If Not.IsOk
								This.Err.SetFrom(.Err)
							ENDIF
						ENDWITH
					ENDIF
				ENDIF
				loRsCtaCteCli = Null
		   Endif
	  	Endif
	ENDIF	
	
	RETURN iif(This.isok, STR(lnNumLegal), Null)
ENDFUNC
*===================================================================
Function i_ListarMotivosTerc(lnIdEmpresa, lcOrigen)
* Diego Piña - 21/12/2005
* Devuelve el motivo asociado a el origen de la factura
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	If This.proclistarex("ListarMotivosTerc", lnIdEmpresa, lcOrigen)
		Return This.Res.Save()
	Endif
	Return Iif(This.IsOk, '', Null)
Endfunc

	*===================================================================
	Function CrearCursorSAPInsertar() 
		Return this.i_CrearCursorSAPInsertar() 
	EndFunc
	*===================================================================

	*===========================================================
	Function i_CrearCursorSAPInsertar() 
		*===========================================================
		* Crea el cursor para Insertar 
		Local loRes, lcXml 
	
	*!* Modificado 18/09/2006 Log de errores de proceso
	*!* Se agrego el campo NumeroSAP
	
	*-- 06/11/2006 Gabriel Gonzalez, cambio de los campos T a C(10) por inversion de fechas
			Create Cursor CurFacTercerosInsertar( ; 
			IdTipoComp 		I,; 
			Idb 			I,; 
			IdFact 			I,; 
			IdEmpresa 		I,; 
			IdRegion 		I,; 
			IdTipoCompDet 	I,; 
			NroFactura 		I,; 
			FhGeneracion 	C(19) Null,; 
			Responsable 	C(254) Null,; 
			IdCliente 		I,; 
			FhImpContable 	C(19) Null,; 
			Paginas 		I,; 
			Estado 			C(1) Null,; 
			Prefijo 		C(this.lnCifraPrefijo) Null,; 
			MontoPendiente  Y Null,; 
			MontoOriginal   Y Null,; 
			Origen 			C(1) Null,; 
			Observaciones   C(254) Null,; 
			TipoCobro 		C(1) Null,; 
			NroCopia 		I Null,; 
			IdSucursal 		I Null,; 
			IdTipocompR 	I Null,; 
			IdbR 			I Null,; 
			IdFactR 		I Null,; 
			Nombre 			C(40) Null,; 
			Calle 			C(100) Null,; 
			Nro 			C(10) Null,; 
			Piso 			C(5) Null,; 
			Dto 			C(15) Null,; 
			IdOrden 		I Null,; 
			IdTipoDoc 		I Null,; 
			NroDocumento 	C(20) Null,; 
			TipoResponsable I Null,; 
			FhIniActEmp 	T Null,; 
			IngBrutosEmp 	C(18) Null,; 
			ImpInternosEmp 	C(18) Null,; 
			FhVtoCaiEmp 	T Null,; 
			NroCaiEmp 		N(18,0) Null,; 
			Emision 		C(1) Null,; 
			ComisionIC 		Y Null,; 
			IdTipocompDoc 	I Null,; 
			IdbDoc 			I Null,; 
			IdMovDoc 		I Null,; 
			Idp 			I Null,; 
			Division 		I Null,; 
			TipoCancel 		C(1) Null,;
			NumeroSAP 		C(18);  
			)
*			FhVtoCaiEmp 	C(19) Null,; 

*-- Codigo original hasta el 06/11/06	
*!*			Create Cursor CurFacTercerosInsertar( ; 
*!*				IdTipoComp I,; 
*!*				Idb I,; 
*!*				IdFact I,; 
*!*				IdEmpresa I,; 
*!*				IdRegion I,; 
*!*				IdTipoCompDet I,; 
*!*				NroFactura I,; 
*!*				FhGeneracion T Null,; 
*!*				Responsable C(254) Null,; 
*!*				IdCliente I,; 
*!*				FhImpContable T Null,; 
*!*				Paginas I,; 
*!*				Estado C(1) Null,; 
*!*				Prefijo C(4) Null,; 
*!*				MontoPendiente Y Null,; 
*!*				MontoOriginal Y Null,; 
*!*				Origen C(1) Null,; 
*!*				Observaciones C(254) Null,; 
*!*				TipoCobro C(1) Null,; 
*!*				NroCopia I Null,; 
*!*				IdSucursal I Null,; 
*!*				IdTipocompR I Null,; 
*!*				IdbR I Null,; 
*!*				IdFactR I Null,; 
*!*				Nombre C(40) Null,; 
*!*				Calle C(100) Null,; 
*!*				Nro C(10) Null,; 
*!*				Piso C(5) Null,; 
*!*				Dto C(15) Null,; 
*!*				IdOrden I Null,; 
*!*				IdTipoDoc I Null,; 
*!*				NroDocumento C(20) Null,; 
*!*				TipoResponsable I Null,; 
*!*				FhIniActEmp T Null,; 
*!*				IngBrutosEmp C(18) Null,; 
*!*				ImpInternosEmp C(18) Null,; 
*!*				FhVtoCaiEmp T Null,; 
*!*				NroCaiEmp N(18,0) Null,; 
*!*				Emision C(1) Null,; 
*!*				ComisionIC Y Null,; 
*!*				IdTipocompDoc I Null,; 
*!*				IdbDoc I Null,; 
*!*				IdMovDoc I Null,; 
*!*				Idp I Null,; 
*!*				Division I Null,; 
*!*				TipoCancel C(1) Null,;
*!*				NumeroSAP C(18);  
*!*				)

		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurFacTercerosInsertar", "FacComprobaTerInsertar") 

		lcXml = loRes.Save()

		Use In CurFacTercerosInsertar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function CrearCursorSAPModificar() 
		Return this.i_CrearCursorSAPModificar() 
	EndFunc
	*===================================================================

	*===========================================================
	Function i_CrearCursorSAPModificar() 
		*===========================================================
		* Crea el cursor para Modificar 
		Local loRes, lcXml 

	*!* Modificado 18/09/2006 Log de errores de proceso
	*!* Se agrego el campo NumeroSAP
	*-- 06/11/2006 Gabriel Gonzalez Modifico los campos T por C por la inversion de Fechas
	*-- 08/06/2021 Damián Agasi parametrizo cantidad de caracteres prefijo
		Create Cursor CurFacTercerosModificar( ; 
			IdTipoComp 		I,; 
			Idb 			I,; 
			IdFact 			I,; 
			FhGeneracion 	C(10),; 
			FhImpContable 	C(10),; 
			NroFactura 		I,; 
			MontoPendiente 	Y,; 
			MontoOriginal 	Y,; 
			Prefijo 		C(this.lnCifraPrefijo),;
			NumeroSAP 		C(18);  
			)

*-- Codigo original hasta el 06/06/2006	
*!*			Create Cursor CurFacTercerosModificar( ; 
*!*				IdTipoComp I,; 
*!*				Idb I,; 
*!*				IdFact I,; 
*!*				FhGeneracion T,; 
*!*				FhImpContable T,; 
*!*				NroFactura I,; 
*!*				MontoPendiente Y,; 
*!*				MontoOriginal Y,; 
*!*				Prefijo C(4),;
*!*				NumeroSAP C(18);  
*!*				)

		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurFacTercerosModificar", "FacComprobaTerModificar") 

		lcXml = loRes.Save()

		Use In CurFacTercerosModificar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function SAPInsertar(lcXml, lcOrigen) 
	*===================================================================
		*- Inserto Facturas/Notas de la Interfaz de SAP 

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'FacComprobaTerInsertar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof

				lcRet = This.ProcInsertar() 
				If Not This.IsOk
					This.Err.SetFrom( This.Err, This.Err.value)
					With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Función = FacComprobaTer.SAPInsertar \ " + This.err.Msg, ;
													 "T", lcOrigen,null,null,null,null,3) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
					EndWith
					Exit
				Endif
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 

	EndFunc 

	*===================================================================
	Function SAPModificar(lcXml, lcOrigen) 
	*===================================================================
		*- Modifico Facturas/Notas de la Interfaz de SAP 

		*!* Modificado 19/09/2006 Log de errores de proceso

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'FacComprobaTerModificar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof
				* lcRet = This.ProcModificar() 
				lcRet =	This.ProcEjecutarRet("SAPModificar", loRs.Fields("IdTipoComp").Value,; 
																loRs.Fields("Idb").Value,; 
																loRs.Fields("IdFact").Value,; 
																loRs.Fields("FhGeneracion").Value,; 
																loRs.Fields("FhImpContable").Value,; 
																loRs.Fields("NroFactura").Value,; 
																loRs.Fields("Prefijo").Value,; 
																loRs.Fields("MontoOriginal").Value; 
																) 
				* loRsCab.Fields("MontoPendiente").Value && Nro. de parámetro 9. No es posible enviarlo, 
				* por lo que le pego el MontoOriginal, que es el mismo valor 
				If Not This.IsOk
					*!* Modificado 19/09/2006 Log de errores de proceso
					If This.err.value = 2 && Registro Inexistente
						*This.err.Reset
						This.Err.SetFrom( This.Err, This.Err.value)
						
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Registro Inexistente para Modificar en Facturas Terceros", "D", lcOrigen,null,null,null,null,32) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
					Else 
						This.Err.SetFrom( This.Err, This.Err.value)
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Función = FacComprobaTer.SAPModificar \ " + This.err.Msg, ;
													 "T", lcOrigen,null,null,null,null,3) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
						Exit
					EndIf	
				Endif
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 

		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 

	EndFunc 

*===================================================================
	Function i_LeerClientexCc(lnCc)
*===================================================================
* Devuelve una lista XML de registros por Documento Raiz
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Res.ReqFormats <> "DS.ADO"
			This.Res.SetReqFormats( "DS.ADO" )
		Endif
		This.Procleer("LeerClientexCC", lnCc)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	ENDFUNC
	
*===================================================================
	Function i_ListarCompNoFacturados(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcMueveStock)
*===================================================================
	* Devuelve una lista XML de registros 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex("ListarCompNoFacturados",lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta , lcMueveStock )
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	ENDFUNC
	
*===================================================================
	Function ListarFacNoCobradas(lnidbempresa,lnIdRegion,lnidcliente)
*===================================================================
	* Devuelve una lista XML de registros 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex("ListarFacNoCobradas",lnidbempresa,lnIdRegion,lnidcliente)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	ENDFUNC
EndDefine 

**************************************************************************************
Define Class faccomprobater As cwrapper OlePublic
**************************************************************************************
*===================================================================
	Function listar(lcxmlerr,lcterminal,lcReqFormats)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_listar();
		))
Endfunc
*===================================================================
*===================================================================
	Function Leer(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdFact)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_leer(lnIdb,lnidmovp);
		))
Endfunc
*===================================================================
*===================================================================
	Function leercompleto(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdFact)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_LeerCompleto(lnIdTipoComp,lnIdb,lnIdFact);
		))
Endfunc
*===================================================================
*===================================================================
	Function Nuevo(lcxmlerr,lcterminal,lcReqFormats)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_nuevo();
		))
Endfunc
*===================================================================
*===================================================================
	Function NuevoCompleto(lcxmlerr,lcterminal,lcReqFormats)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_NuevoCompleto();
		))
Endfunc
*===================================================================
*===================================================================
	Function insertar(lcxmlerr,lcterminal,lcReqFormats,lcXml,lcPais,lcTipo)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_insertar(lcXml,lcPais,lcTipo);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxcodi(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxcodi(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxnrolegali(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxnrolegali(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxfechageni(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxfechageni(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxccfhgeni(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxccfhgeni(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxclifhgenI(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxclifhgenI(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta);
		))
Endfunc
*===================================================================
	Function ListarxCompAsocI(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidtipocompDoc,lnIdbDoc,lnnrocomp)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_ListarxCompAsocI(lnidbempresa,lnIdRegion,lnidtipocompDoc,lnIdbDoc,lnnrocomp);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxcod(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxcod(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxcodviejo(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxcodviejo(lnempresa, lnregion,lnIdTipoCompDet,lnIdb,lnidmov , lcMueveStock);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxnrolegal(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcMueveStock )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxnrolegal(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcMueveStock );
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxnrolegalviejo(lcxmlerr,lcterminal,lcReqFormats,lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcCual )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxnrolegalviejo(lnempresa, lnregion,lnidtipodoc,lnnrosuc,lnnrocomp , lcCual );
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxfechagen(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcMueveStock )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxfechagen(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcMueveStock );
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxfechagenviejo(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcCual )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxfechagenviejo(lnidbempresa,lnIdRegion,ldfhgendesde,ldfhgenhasta , lcCual );
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxPendientePagoIC(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_ListarxPendientePagoIC(lnidbempresa);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxccfhgen(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcMueveStock )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxccfhgen(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcMueveStock );
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxccfhgenViejo(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcCual )
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxccfhgenViejo(lnidbempresa,lnIdRegion,lncc,ldfhgendesde,ldfhgenhasta , lcCual );
		))
Endfunc
*===================================================================
*===================================================================
Function listarxclientefhgen(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcMueveStock)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxclientefhgen(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcMueveStock);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxclientefhgenViejo(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcCual)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxclientefhgenViejo(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcCual);
		))
Endfunc
*===================================================================
*!*		*===================================================================
*!*		Function ModificarEstado(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdFact,lcMarca)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
*!*					this.bizent.i_ModificarEstado(lnIdTipoComp,lnIdb,lnIdFact,lcMarca);
*!*				))
*!*		Endfunc
*!*		*===================================================================
*===================================================================
	Function reimpresioncomp(lcxmlerr,lcterminal,lcReqFormats,lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_reimpresioncomp(lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp);
		))
Endfunc
*===================================================================
*===================================================================
	Function asignarnumlegal(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdFact,lnnrocomplegal,lcts)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.asignarnumlegal(lnIdTipoComp,lnIdb,lnIdFact,lnnrocomplegal,lcts);
		))
Endfunc
*===================================================================
*===================================================================
	Function generarlibroivaventas(lcxmlerr,lcterminal,lcReqFormats, ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_generarlibroivaventas(ldfechadesde,ldfechahasta,lnIdEmpresa,lnIdRegion);
		))
Endfunc
*===================================================================
*===================================================================
	Function GenerarLibroIvaCompras(lcxmlerr,lcterminal,lcReqFormats,ldDesde,ldHasta,lnempresa,lnregion,lnTipo)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_GenerarLibroIvaCompras(ldDesde,ldHasta,lnempresa,lnregion,lnTipo);
		))
Endfunc
*===================================================================
*===================================================================
	Function listarxid(lcxmlerr,lcterminal,lcReqFormats, lcXml, lcxmltag, lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_listarxid(lcXml, lcxmltag, lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta);
		))
Endfunc
*===================================================================
*===================================================================
	Function compararmontos(lcxmlerr,lcterminal,lcReqFormats, lnIdTipoComp,lnIdb,lnIdFact)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_compararmontos(lnIdTipoComp,lnIdb,lnIdFact);
		))
Endfunc
*===================================================================
*===================================================================
	Function generarinterco(lcxmlerr,lcterminal,lcReqFormats,lnIdbOrigen,lnIdMovOrigen,lnIdTipoCompDetOrigen,lnIdbDestino,lnIdMovDestino,lnIdTipoCompDetDestino,lcts,lcPais,lcAplicacion)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_generarinterco(lnIdbOrigen,lnIdMovOrigen,lnIdTipoCompDetOrigen,lnIdbDestino,lnIdMovDestino,lnIdTipoCompDetDestino,lcts,lcPais,lcAplicacion);
		))
Endfunc
*===================================================================
*===================================================================
	Function ActuaMontoPend(lcxmlerr,lcterminal,lcReqFormats, lnIdTipoComp, lnIdb, lnIdFact, lymontofacturado, lcts)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.ActuaMontoPend(lnIdTipoComp, lnIdb, lnIdFact, lymontofacturado, lcts);
		))
Endfunc
*===================================================================

*===================================================================
* Modificado 10MAY06 por BackOffice 
*!*	*===================================================================
*!*		Function ListarxIdCliente(lcxmlerr,lcterminal,lcReqFormats, lnIdb, lnIdTipoComp, lnidcliente , lcOrigen)
*!*	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		Return This.retornarresultado( @lcxmlerr, ;
*!*			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
*!*			This.bizent.i_ListarxIdCliente(lnIdb, lnIdTipoComp, lnidcliente , lcOrigen);
*!*			))
*!*	Endfunc
*===================================================================
	Function ListarxIdCliente(lcxmlerr,lcterminal,lcReqFormats, lnIdb, lnIdTipoComp, lnidcliente , lcOrigen, lnIdSucursal)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ListarxIdCliente(lnIdb, lnIdTipoComp, lnidcliente , lcOrigen, lnIdSucursal);
		))
EndFunc 
*===================================================================

*===================================================================
	Function ListarPendxXML(lcxmlerr,lcterminal,lcReqFormats,lcXml, lcTag)
* Servicio para BOF
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ListarPendxXML(lcXml, lcTag);
		))
Endfunc
*===================================================================
*===================================================================
* Reportes
	Function RPTListar(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_RPTListar(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen);
		))
Endfunc
*===================================================================
*===================================================================
* Reportes - Libro Iva
	Function RPTLibroIvaComp(lcxmlerr,lcterminal,lcReqFormats,ldDesde,ldHasta,lnempresa,lnregion,lnTipo)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_RPTLibroIvaComp(ldDesde,ldHasta,lnempresa,lnregion,lnTipo);
		))
Endfunc
*===================================================================
*===================================================================
* Reportes - Libro Iva
	Function ListarCPE(lcxmlerr,lcterminal,lcReqFormats,lxClientes,lxTagClientes)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ListarCPE(lxClientes,lxTagClientes);
		))
Endfunc
*===================================================================
	Function CancelarIC(lcxmlerr,lcterminal,lcReqFormats,lcXml1)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_CancelarIC(lcXml1);
		))
Endfunc
*===================================================================
	Function ObtenerIdpIC(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lcPais, lcAplicacion)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_ObtenerIdpIC(lnIdEmpresa, lcPais, lcAplicacion);
		))
Endfunc

*===================================================================
	Function CrearCursorCancelIC(lcxmlerr,lcterminal,lcReqFormats)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_CrearCursorCancelIC();
		))
Endfunc
*===================================================================
	Function CambiarEstadoEmitido(lcxmlerr, lcterminal, lcReqFormats, lnIdTipoComp, lnIdb, lnIdFact, lcEstado)
*===================================================================
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_CambiarEstadoEmitido(lnIdTipoComp, lnIdb, lnIdFact, lcEstado);
		))
Endfunc
*===================================================================
	Function RPTListarNComp(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta, lnIdTipoComp)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_RPTListarNComp(lnIdEmpresa, lnIdRegion, ldfhdesde, ldfhhasta, lnIdTipoComp);
		))
Endfunc
*===================================================================
	Function EliminarCancelIC(lcxmlerr,lcterminal,lcReqFormats,lcXml1)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_EliminarCancelIC(lcXml1);
		))
Endfunc
*===================================================================
Function RPTListarTerc(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_RPTListarTerc(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen);
		))
Endfunc
*===================================================================
*===================================================================
Function RPTListarCarnes(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_RPTListarCarnes(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,lnNroNotaDesde,lnNroNotaHasta,ldFhGeneracionDesde,ldFhGeneracionHasta,lcEstado, lnidfac, lcorigen);
		))
Endfunc
*===================================================================

*===================================================================
*- Servicio para BOF, por Esteban Martínez 12/02/2005 
Function CambEstadoxXml(lcXmlErr,lcTerminal,lcReqFormats, lcXml, lcTag, lcEstado) 
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*-- Cambia el Estado de las Facturas por Xml con control de concurrencia 
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
		This.BizEnt.i_CambEstadoxXml(lcXml, lcTag, lcEstado); 
		))
Endfunc
*===================================================================
*===================================================================
*- Servicio para BOF, por Esteban Martínez 12/02/2005 
Function ActPendyEstxXml(lcXmlErr,lcTerminal,lcReqFormats, lcXml, lcTag) 
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*-- Actualiza el MontoPendiente y el Estado de las Facturas por Xml con control de concurrencia 
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
		This.BizEnt.i_ActPendyEstxXml(lcXml, lcTag); 
		))
Endfunc
*===================================================================
*===================================================================
Function InsertarCarnes(lcxmlerr,lcterminal,lcReqFormats,lcXml,lcPais)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_InsertarCarnes(lcXml,lcPais);
		))
Endfunc
*===================================================================
*===================================================================
Function ActualizarCopias(lcxmlerr,lcterminal,lcReqFormats, lcXml, lctag)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ActualizarCopias(lcXml, lctag);
		))
Endfunc
*===================================================================
*===================================================================
*- Servicio para Aprobar las facturas a terceros, por Diego Piña 19/09/2005
Function AprobarFacturasTerc(lcXmlErr, lcTerminal, lcReqFormats, lnIdTipoComp, lnIdb, lnIdFact)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_AprobarFacturasTerc(lnIdTipoComp, lnIdb, lnIdFact);
		))
ENDFUNC
*===================================================================
*===================================================================
Function CambiarEstadoEmitidoXML(lcxmlerr, lcterminal, lcReqFormats, lxFac,lxTag, lcEstado)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - -- - - - ----------------------------------------------
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_CambiarEstadoEmitidoXML(lxFac,lxTag, lcEstado);
		))
Endfunc
*===================================================================
*===================================================================
Function RPTListarAprobadas(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa,lnIdRegion, lnIdb, lcTipo, lcLetra,lcEstado,lcOrigen)
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_RPTListarAprobadas(lnIdEmpresa,lnIdRegion, lnIdb, lcTipo, lcLetra,lcEstado,lcOrigen);
		))
EndFunc	
*===================================================================
*- Servicio para generar la contabilidad de las facturas de ON al imprimirse, por Diego Piña 13/10/2005
Function ContabilidadFactPreImp(lcXmlErr, lcTerminal, lcReqFormats, lnIdTipoComp, lnIdb, lnIdFact, lnNroFactura, lnContador)
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ContabilidadFactPreImp (lnIdTipoComp, lnIdb, lnIdFact, lnNroFactura);
		))
Endfunc
*===============================================================================================================
Function RPTListarTercxXml(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag,lcEstado,lcOrigen)
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_RPTListarTercxXml(lcXml,lcTag,lcEstado,lcOrigen);
		))
EndFunc	
*===============================================================================================================
FUNCTION ListarMotivosTerc(lcXmlErr,lcTerminal,lcReqFormats, lnIdEmpresa, lcOrigen)
* Diego Piña - 21/12/2005
* Devuelve el motivo asociado a el origen de la factura
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarMotivosTerc(lnIdEmpresa, lcOrigen);
		))
ENDFUNC

*===============================================================================================================
FUNCTION LeerClientexCc(lcXmlErr,lcTerminal,lcReqFormats, lnCc)
* Alejandro Valente - 28/02/2007
* Devuelve el cliente / sucursal relacionado al cc
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_LeerClientexCc(lnCc);
		))
ENDFUNC


*===================================================================
Function ListarCompNoFacturados(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcMueveStock)
*Silvio Justiniano - 12/05/2008
*Lista los comp no facturados.
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.i_ListarCompNoFacturados(lnidbempresa,lnIdRegion,lnidcliente,ldfhgendesde,ldfhgenhasta, lcMueveStock);
		))
Endfunc

*===================================================================
Function ListarFacNoCobradas(lcxmlerr,lcterminal,lcReqFormats,lnidbempresa,lnIdRegion,lnidcliente)
*Silvio Justiniano - 22/08/2008
*Lista los facturas no cobradas
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Return This.retornarresultado( @lcxmlerr, ;
		iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		this.bizent.ListarFacNoCobradas(lnidbempresa,lnIdRegion,lnidcliente);
		))
Endfunc

Enddefine

