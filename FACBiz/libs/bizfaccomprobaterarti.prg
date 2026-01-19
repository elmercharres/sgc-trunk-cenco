#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizFacComprobaTerArti As BizFACCabValorizacion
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
	
	lnLongPrefijo = 5
	ForzarSubEnt = "ComproTerTotal,ComproTerDoc,ComproTerMotivo,Comprotertotalcont"

* Array de nombres de las subentidades POSIBLES
	Protected nomsubent[4]
	nomsubent[1] = "ComproTerTotal"
	nomsubent[2] = "ComproTerDoc"
	nomsubent[3] = "ComproTerMotivo"
	nomsubent[4] = "Comprotertotalcont"
*	nomsubent[5] = "ComprobaterTotalIVA"	

* Array de nombres de las subentidades POSIBLES
*	Protected nomsubent[5]
*	nomsubent[1] = "ComproTerArti"

	
	IdTipoComp = 0
	Protected Estado
	Protected Pais
	Protected Aplicacion
	Protected lcXmlArtiId
	Protected ResAux && Para no "ensuciar" el Res original.
	Protected NroErrorSalida && Es el Nro de error cuando lo fuerzo por un error de validacion
&& solamente y asi en la pantalla setea y pregunta por ese error asi
&& o muestra un errwarning o un mensaje
	NroErrorSalida = 15

*!*		Protected TipoDocumento && Para ver que tipo de documento de la OC es.
*!*		TipoDocumento = ''

*!*		Protected PD && Para ver que tipo de documento de la OC es.
*!*		PD = ''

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
		
*!*			If This.IsOk
*!*				With This.CrearSubEnt( This.nomsubent[5] )  && crea subentidad, le asocia Res, etc
*!*					If Not .NuevoV()
*!*						This.Err.SetFrom( .Err)
*!*					Endif
*!*				Endwith
*!*			Endif

		Return This.IsOk
	ENDFUNC
	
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

*================================================================================
	Function i_insertar(lcXml,lcPais ,lcTipo, LcNroCliente, lcNroSucursal, lcTransf, lcXMLRemito) 
*--------------------------------------------------------------------------------
	* Diego Piña: 15/11/2005 - Para generar una fatura a terceros por artículos
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcEstructura
*================================================================================
		Local loRS As ADODB.RecordSet, loRsArt As ADODB.RecordSet
		Local loRsFijo As ADODB.RecordSet, loRsVar As ADODB.RecordSet
		Local loRsTotalFijo As ADODB.RecordSet, loRsTotalVar As ADODB.RecordSet
		Local loRsSS As ADODB.RecordSet
		Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo
		Local lcResult, lcRet
		Local lcXml, lcXmlStock, lcXmlAsiento, lcXmlArticulos
		Local lnIdb, lnIdTipo, llGeneraMoviStock ,loRsMot
		Local lnporcIVA, lnSSant, lnSumaSs, lnSumaSSB, lnSumaTotal, lnSumaTotalB, lnIva, lnIvaB
		Local lcXmlSAP, lcPD, lnCC, lcFecha, LCXMLCC, LCXMLREMITO
		LOCAL loresaux
		Local LORSCONT, LORESCC
		Local lcEstructura

		*-- Defino el código de país
		This.CodigoPais = lcPais

		*-- prepara datos y subentidades
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		*-- Se fuerza el nombre de la tabla de cabecera
*--		This.NomTabla = "ComprobaTer"
		*-- Preparo RecordSets
		If This.IsOk
			loRS 		= This.Res.GetRS(This.NomTabla)
			loRsArt 	= This.Res.GetRS("ComproTerArti")
			loRsFijo 	= This.Res.GetRS("ComproTerArtiFijo")
*			loRsVar 	= This.Res.GetRS("ComproTerArtiVar")

			loRsSS 		= This.Res.GetRS("ComproTerTotalSS")
			loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")

			loRsTotalVar = This.Res.GetRS("ComproTerTotalVar")
			loRsMot      = This.Res.GetRS("ComproTerMotivo")
			loRsCont	 = This.Res.GetRs("Comprotertotalcont")
		Endif

		*-- Guardo un xml de los artículos antes que sufra updates para luego controlar el stock
		lcXmlArticulos = this.res.save("ComproTerArti")
SET STEP ON
		*-- Tomo algunos datos y cargo otros
		If This.IsOk And loRS.RecordCount > 0 then
			This.IdTipoComp = loRS.Fields("IdTipoComp").Value
			lnIdEmpresa		= loRS.Fields("IdEmpresa").Value
			lnIdRegion 		= loRS.Fields("IdRegion").Value
			lnIdb 			= loRS.Fields("Idb").Value

			&& Emision = S : Factura por Transferencia
			&& Emision = N : Factura cargando a mano los artículos
			loRS.Fields("Emision").Value 	= lcTransf && Este campo se levanta cuando vuelve el comprobante en la cta cte del cliente para saber si mueve stock o no.
			loRS.Fields("Estado").Value 	= ESTADO_FACTER_GENERADA && "G"
			loRS.Fields("Origen").Value 	= "A"
			
*!*				lcFecha = RIGHT('00' + lTRIM(str(DAY(DATE()))),2)
*!*				lcFecha = lcFecha + "/" + RIGHT('00' + lTRIM(str(MONTH(DATE()))),2) 
*!*				lcFecha = lcFecha + '/' + RIGHT('0000' + ltrim(str(YEAR(DATE()))),4)
*!*				loRs.Fields("FhGeneracion").Value = lcFecha			
		
*!*				loRS.Fields("MontoPendiente").Value        = loRsTotalFijo.Fields("totalimp").Value
*!*				loRS.Fields("MontoOriginal").Value 	       = loRsTotalFijo.Fields("totalimp").Value
			loRS.Fields("MontoPendiente").Value        = 0
			loRS.Fields("MontoOriginal").Value 	       = 0
*!*				loRsTotalFijo.Fields("totalimpBase").Value = loRsTotalFijo.Fields("totalimp").Value
*!*				
*!*				loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = loRsTotalFijo.Fields("CBrutoImp").Value
*!*				loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = loRsTotalFijo.Fields("CPrecioImp").Value
*!*				loRsTotalFijo.Fields("CFactImpBase").Value 		 = loRsTotalFijo.Fields("CFactImp").Value
*!*				loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = loRsTotalFijo.Fields("CFactSImpImp").Value
*!*				loRsTotalFijo.Fields("CNetoImpBase").Value 		 = loRsTotalFijo.Fields("CNetoImp").Value 
*!*				loRsTotalFijo.Fields("RecImpBase").Value 		 = loRsTotalFijo.Fields("RecImp").Value 
*!*				loRsTotalFijo.Fields("RecFinImpBase").Value 	 = loRsTotalFijo.Fields("RecFinImp").Value
*!*				loRsTotalFijo.Fields("OtrosGastosImpBase").Value = loRsTotalFijo.Fields("OtrosGastosImp").Value
*!*				loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = loRsTotalFijo.Fields("DtoCajaImp").Value
*!*				loRsTotalFijo.Fields("IVAImpBase").Value 		 = loRsTotalFijo.Fields("IVAImp").Value 
*!*				loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = loRsTotalFijo.Fields("IVAExentoImp").Value
*!*				loRsTotalFijo.Fields("ImpIntImpBase").Value		 = loRsTotalFijo.Fields("ImpIntImp").Value

		Endif

		*-- Traigo el idb de la administración
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		Endif

		*-- Traigo el prefijo
		If This.IsOk
			*-- Se obtiene el prefijo del cc y no el de administración
			*--lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm)		
			lnPrefijo = This.ObtenerPrefijoInterno(lnIdb)
			*-- cargo el prefijo
			If This.IsOk
				loRS.Fields("Prefijo").Value = lnPrefijo
			Endif
		Endif

*!*		*-- obtengo el IVA
*!*			If This.IsOk
*!*				lnporcIVA = This.ObtenerIva()
*!*			Endif

	*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		Endif

		If This.IsOk
*!*				loRsArt.Sort = "SS ASC"
*!*				lnSumaTotal  = 0
*!*				lnSumaTotalB = 0
*!*				
*!*				If loRsArt.RecordCount > 0
*!*					loRsArt.MoveFirst
*!*					Do While (Not loRsArt.Eof)
*!*						lnSSant = loRsArt.Fields("SS").Value
*!*						lnSumaSs  = 0
*!*						lnSumaSSB = 0

*!*						*-- Por Sector Sección (SS)
*!*						Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
*!*							lnId = loRsArt.Fields("Id").Value
*!*							loRsFijo.Filter = 'Id= ' + Transform(lnId)
*!*							IF loRsFijo.RecordCount > 0
*!*								IF EMPTY(LoRsFijo.Fields("Cantidad").Value)
*!*									loRsFijo.Fields("Cantidad").Value 		    = loRsArt.Fields("Cantidad").Value
*!*								ENDIF
*!*								IF EMPTY(LoRsFijo.Fields("SS").Value) OR LoRsFijo.Fields("SS").Value = 0
*!*									loRsFijo.Fields("SS").Value 			    = loRsArt.Fields("SS").Value
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IdInt").Value)
*!*									loRsFijo.Fields("IdInt").Value 			    = loRsArt.Fields("IdInt").Value
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("TotalImp").Value)
*!*									loRsFijo.Fields("TotalImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("TotalImpBase").Value)
*!*									loRsFijo.Fields("TotalImpBase").Value 	    = loRsFijo.Fields("TotalImp").Value
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CBrutoImpBase").Value)
*!*									loRsFijo.Fields("CBrutoImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CPrecioImpBase").Value)
*!*									loRsFijo.Fields("CPrecioImpBase").Value     = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactImpBase").Value)
*!*									loRsFijo.Fields("CFactImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactSImpImpBase").Value)
*!*									loRsFijo.Fields("CFactSImpImpBase").Value   = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CNetoImpBase").Value)
*!*									loRsFijo.Fields("CNetoImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecImpBase").Value)
*!*									loRsFijo.Fields("RecImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecFinImpBase").Value)
*!*									loRsFijo.Fields("RecFinImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("OtrosGastosImpBase").Value)
*!*									loRsFijo.Fields("OtrosGastosImpBase").Value = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("DtoCajaImpBase").Value)
*!*									loRsFijo.Fields("DtoCajaImpBase").Value 	= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAImpBase").Value)
*!*									loRsFijo.Fields("IVAImpBase").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAExentoImpBase").Value)
*!*									loRsFijo.Fields("IVAExentoImpBase").Value   = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("ImpIntImpBase").Value)
*!*									loRsFijo.Fields("ImpIntImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CBrutoImp").Value)
*!*									loRsFijo.Fields("CBrutoImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CPrecioImp").Value)
*!*									loRsFijo.Fields("CPrecioImp").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactImp").Value)
*!*									loRsFijo.Fields("CFactImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactSImpImp").Value)
*!*									loRsFijo.Fields("CFactSImpImp").Value 	    = 0.01 
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CNetoImp").Value)
*!*									loRsFijo.Fields("CNetoImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecImp").Value)
*!*									loRsFijo.Fields("RecImp").Value 			= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecFinImp").Value)
*!*									loRsFijo.Fields("RecFinImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("OtrosGastosImp").Value)
*!*									loRsFijo.Fields("OtrosGastosImp").Value 	= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("DtoCajaImp").Value)
*!*									loRsFijo.Fields("DtoCajaImp").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAImp").Value)
*!*									loRsFijo.Fields("IVAImp").Value 			= 0.01 
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAExentoImp").Value)
*!*									loRsFijo.Fields("IVAExentoImp").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("ImpIntImp").Value)
*!*									loRsFijo.Fields("ImpIntImp").Value 		    = 0.01
*!*								ENDIF
*!*								
*!*								*-- Para que no sume varias veces el 0.01
*!*								IF NOT EMPTY(lnSumaSs) AND loRsFijo.Fields("TotalImp").Value = 0.01
*!*									lnSumaSs = lnSumaSs
*!*								ELSE
*!*									lnSumaSs = lnSumaSs + (loRsFijo.Fields("TotalImp").Value * loRsFijo.Fields("Cantidad").Value)
*!*								ENDIF
*!*								
*!*								*-- Para que no sume varias veces el 0.01
*!*								IF NOT Empty(lnSumaSSB) AND loRsFijo.Fields("TotalImpBase").Value = 0.01
*!*									lnSumaSSB = lnSumaSSB
*!*								ELSE
*!*									lnSumaSSB = lnSumaSSB + (loRsFijo.Fields("TotalImpBase").Value * loRsFijo.Fields("Cantidad").Value)
*!*								ENDIF		
*!*							ENDIF
*!*							
*!*							loRsFijo.Filter = ''
*!*							loRsArt.MoveNext

*!*						ENDDO

*!*						*-- Totales por sector sección
*!*						If Not Empty(lnSumaSSB)
*!*							loRsSS.AddNew
*!*							loRsSS.Fields("SS").Value 				= lnSSant
*!*							loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL)
*!*							loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL)
*!*						Endif
*!*						
*!*						*-- Totales
*!*						lnSumaTotal  = lnSumaTotal  + lnSumaSs
*!*						lnSumaTotalB = lnSumaTotalB + lnSumaSSB

*!*					Enddo
*!*				Endif

*!*				If This.IsOk
*!*					*-- Redondeos
*!*					lnSumaTotal		= Round(lnSumaTotal,  REDONDEO_TOTAL )
*!*					lnSumaTotalB	= Round(lnSumaTotalB, REDONDEO_TOTAL )
*!*					lnIva			= Round(lnSumaTotal  * lnporcIVA / 100, REDONDEO_TOTAL )
*!*					lnIvaB			= Round(lnSumaTotalB * lnporcIVA / 100, REDONDEO_TOTAL )
*!*					
*!*					*--RecordSets de Totales
*!*	*				loRsTotalFijo.Fields("TotalImpBase").Value 		 = lnSumaTotalB + lnIvaB
*!*					loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = 0.01 && Por ahora fijo
*!*					loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = 0.01
*!*					loRsTotalFijo.Fields("CFactImpBase").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = lnSumaTotalB
*!*					loRsTotalFijo.Fields("CNetoImpBase").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("RecImpBase").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("RecFinImpBase").Value 	 = 0.01
*!*					loRsTotalFijo.Fields("OtrosGastosImpBase").Value = 0.01
*!*					loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = 0.01
*!*					loRsTotalFijo.Fields("IVAImpBase").Value 		 = lnIvaB
*!*					loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = 0.01
*!*					loRsTotalFijo.Fields("TotalImp").Value 			 = lnSumaTotal + lnIva
*!*					loRsTotalFijo.Fields("CBrutoImp").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("CPrecioImp").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("CFactImp").Value 			 = 0.01
*!*					loRsTotalFijo.Fields("CFactSImpImp").Value 		 = lnSumaTotal
*!*					loRsTotalFijo.Fields("CNetoImp").Value 			 = 0.01
*!*					loRsTotalFijo.Fields("RecImp").Value 			 = 0.01
*!*					loRsTotalFijo.Fields("RecFinImp").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("OtrosGastosImp").Value 	 = 0.01
*!*					loRsTotalFijo.Fields("DtoCajaImp").Value 		 = 0.01
*!*					loRsTotalFijo.Fields("IVAImp").Value 			 = lnIva
*!*					loRsTotalFijo.Fields("IVAExentoImp").Value 		 = 0.01
*!*				Endif


*---* DIEGO PIÑA - 20060110: Lo comenté porque los conceptos variables de la factura no tienen que ser insertados en los
*---*                        conceptos variables de los artículos.
*!*				If This.IsOk And loRsArt.RecordCount > 0
*!*					loRsTotalVar.Filter = "IdConcepto < " + Alltrim(Str(CONCEPTO_MAXIMO_IMPUESTOS)) + " or IdConcepto >= " + Alltrim(Str(CONCEPTO_MINIMO_IMPUESTOS))
*!*					loRsTotalVar.Sort = "IdConcepto ASC"
*!*					
*!*					If loRsTotalVar.RecordCount > 0
*!*						loRsTotalVar.MoveFirst
*!*						
*!*						Do While Not loRsTotalVar.Eof
*!*							loRsArt.MoveFirst
*!*							
*!*							Do While Not loRsArt.Eof
*!*								loRsVar.AddNew
*!*								loRsVar.Fields("Id").Value 				   = loRsArt.Fields("Id").Value
*!*								loRsVar.Fields("Scanning").Value 		   = loRsArt.Fields("Scanning").Value
*!*								loRsVar.Fields("UxB").Value 			   = loRsArt.Fields("UxB").Value
*!*								loRsVar.Fields("IdConcepto").Value 		   = loRsTotalVar.Fields("IdConcepto").Value
*!*								loRsVar.Fields("Importe").Value 		   = loRsTotalVar.Fields("Importe").Value
*!*								loRsVar.Fields("ImporteBase").Value 	   = loRsTotalVar.Fields("Importe").Value

*!*								loRsArt.MoveNext
*!*							Enddo

*!*							loRsTotalVar.MoveNext
*!*						Enddo
*!*					Endif
*!*					loRsTotalVar.Filter = ""
*!*				Endif

			IF This.IsOk
				loResCC = CREATEOBJECT("CRES")
				loResCC.ReqFormats = 'DS.ADO'
				loResCC.DefaultTableType = 'C'
				LoResCC.SetTableDef (0, , ,"CC", "idb I, cc I, PD c(1)")
				lcXmlCC = This.InvocarOtraAPP( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)	
				loResCC = NULL
			ENDIF
			
			IF This.IsOk
				SELECT CC
				Count For Not Deleted() To lnTotalCC
				IF lnTotalCC > 0
					SELECT CC
					LOCATE FOR idb = lnidb
					IF FOUND()
						lnCC = CC.CC
						lcPD = CC.PD
					ENDIF
				ENdif
			ENDIF

			
			*-- Si no es transferencia mueve stock.			
			IF lcTransf = 'N'
				llGeneraMoviStock = .T.
*!*					If This.IsOk
*!*						lnIdTipo = This.ObtenerTipoCC(lnIdb)
*!*						If This.IsOk And (lnIdTipo = 'C' Or lnIdTipo = 'D')
*!*							llGeneraMoviStock = .F.
*!*						Else
*!*							llGeneraMoviStock = .T.
*!*						ENDIF
*!*	*!*					IF llGeneraMoviStock = .T.
*!*	*!*						IF lcPD = 'S'
*!*	*!*							llGeneraMoviStock = .F.
*!*	*!*						ENDIF
*!*	*!*					ENDIF
*!*					ENDIF

				*-- Genero el Xml del Stock si corresponde
				If This.IsOk And llGeneraMoviStock
					IF loRS.Fields("IdTipoComp").Value <> 7
						*Alejandro Valente: 06/06/07 Para telegramas no se controla Stock
						If lcTipo = ESTADO_TELEGRAMA
							lcXmlStock = This.PrepararMoviStock(lcPD)
						Else
							If this.ControlStock(lcXmlArticulos, lnIdb, lcPD)
								lcXmlStock = This.PrepararMoviStock(lcPD)
							Endif
						Endif
*!*							*Daniel Lacunza: Acá se valida el control de Stock (29/09/2006)
*!*							IF this.ControlStock(lcXmlArticulos, lnIdb, lcPD)
*!*								lcXmlStock = This.PrepararMoviStock(lcPD)
*!*							ENDIF
						
					*-- DIEGO PIÑA: Se comenta por definición pasado por Bernad.
					*-- El movimiento de stock se hace directamente cuando vuelve el comprobane legal.
*!*					ELSE
*!*						lcXmlStock = This.PrepararMoviStock(lcPD)
					ENDIF
				ENDIF
			ENDIF
		ENDIF

		*--------------------
		*--    ASIENTO
		*--------------------
*!*			Local lnTotalFacturado ,  lnIVAExento , lnCP , lnIva ,lnIdEmpOrigen ,lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta
			lcXmlAsiento =""
*!*			*--Seba 10/02/2005
*!*			If This.IsOk
*!*				
*!*				If lnIdEmpresa = 1
*!*					lnIdEmpOrigen     = loRs.Fields("IdEmpresa").Value
*!*					lnIdTipoCompDet   = loRs.Fields("idTipoCompDet").Value 
*!*					lnTotalFacturado  = loRsTotalFijo.Fields("totalimpbase").Value
*!*					lnIVAExento       = loRsTotalFijo.Fields("ivaexentoimpbase").Value
*!*					lnCP              = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
*!*					lnIva             = loRsTotalFijo.Fields("ivaimpbase").Value
*!*					lnImpInt          = loRsTotalFijo.Fields("impintimp").Value
*!*					lnCuenta          = loRsMot.Fields("idCuenta").value
*!*					lnSubCuenta       = loRsMot.Fields("idSubCuenta").value

*!*					If This.IsOk
*!*						lcXmlAsiento = This.GenerarXMLAsientoTerceros(lnIdEmpOrigen,lnIdbAdm ,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , "A")
*!*					Endif
*!*				Endif
*!*					
*!*			Endif
*!*			*--Grabo en la Cuenta Corriente 
*!*			If This.IsOK
*!*				If lnIdEmpresa = 1
*!*					This.PrepararCtaCteCli()	
*!*				Endif
*!*			ENDIF
		
*======================================================================
*======================================================================
*======================================================================

	*-- Genero XML de estructura SAP

		lcXmlSAP = this.GenerarXMLEstructuraSAP(lcTipo, LcNroCliente, lcNroSucursal)
		
	*-- Borro la estructura de Valor Base Cont para que no inserte registros
		IF loRsCont.RecordCount > 0
			loRsCont.delete
		ENDIF	

	*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk And This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables(lcXml, "Upsert", "I")
		Endif
SET STEP ON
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
*!*				If lnIdEmpresa = 1
*!*					lcXml = This.Res.Save(This.NomTabla,"CtaCteCliente")
*!*				Else
*!*					lcXml = This.Res.Save(This.NomTabla,'*')				
				lcXml = This.Res.Save(This.NomTabla,'ComproTerArti')

*!*				Endif
		Endif

		*!*	Alejandro Valente 20/03/2007 Para Telegramas armo el XML con el Remito a Insertar
		*!*	07/06/2007 Si la cantidad de artículos del telegram no supera el máximo permitido, acá armo el xml del remito, 
		*!*	sino ya viene armado de i_insertarTelegrama y lo que hago es actualizar el IdFact
		IF EMPTY(lcXMLRemito)
			If This.IsOk
				Create Cursor auxRem(prefrem int, nrorem int, particion int, cantparticion int, idtipocomp int, idb int , idfact int)
				If lcTipo = ESTADO_TELEGRAMA
					Select auxRem
					With loRS
						If .RecordCount > 0
							.MoveFirst
							Append Blank
							Replace prefrem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,8,4)), ;
								nrorem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,12,8)), ;
								particion WITH 1, ;
								cantparticion WITH 1, ;
								idtipocomp WITH loRS.Fields("Idtipocomp").Value, ;
								idb WITH loRS.Fields("idb").Value, ;
								idfact WITH loRS.Fields("idfact").Value
						Endif
					EndWith
				Endif
			Endif

			IF This.Isok
				loresaux = This.Global.GetResource()
				*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
				loresaux.DefaultTableType = 'C'
				loresaux.ReqFormats = 'TS.ATT'
				loresaux.AddCursor('auxRem')
				lcXMLRemito = loresaux.Save('auxRem')
			Endif
		Else
			*!*	Agrego el IdFact al xml de Remitos
			If This.isok
				*-- Armo un cursor con los resultados
				lcEstructura = "prefrem I, nrorem I, particion I, cantparticion I, idtipocomp I, idb I, idfact I"
				loresaux = CREATEOBJECT("cres")
				loresaux.ReqFormats = "DS.ADO"
				loresaux.DefaultTableType = "C"
				loresaux.SetTableDef (0, , ,'auxRem', lcEstructura)
				loresaux.Load(lcXMLRemito)
				loresaux = NULL
			Endif

			If This.Isok
				Select auxRem
				With loRS
				If .RecordCount > 0
						.MoveFirst
						Replace idfact WITH loRS.Fields("idfact").Value
					Endif
				EndWith
			Endif

			*!*	Con el cursor armo el XML del remito
			IF This.Isok
				loresaux = This.Global.GetResource()
				*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
				loresaux.DefaultTableType = 'C'
				loresaux.ReqFormats = 'TS.ATT'
				loresaux.AddCursor('auxRem')
				lcXMLRemito = loresaux.Save('auxRem')
			Endif
		Endif

	*-- invoca al componente transaccional y retorna
		If This.IsOk
			lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlSAP, lcXmlStock, lcXMLRemito )
		Endif

	*-- Devuelvo el número de secuencia
		If This.IsOk
			lcResult = RIGHT('00' + ALLTRIM(STR(This.IdTipoComp)),2) + "-" + RIGHT('0000' + ALLTRIM(STR(lnCC)),4) + "-" + RIGHT('00000000' + Alltrim(Str(This.idinterno)),8)
		Endif

	*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
		If This.UsaManliba
			This.EliminarTMP()
		Endif

		loRS 			= Null
		loRsArt 		= Null
		loRsVar 		= Null
		loRsSS 			= Null
		loRsTotalFijo 	= Null
		loRsTotalVar 	= Null
		LORSCONT		= Null
		LORESCC			= Null

		Return Iif(This.IsOk, lcResult , Null)
	Endfunc
	
	*===============================================================================================================
	FUNCTION GenerarXMLEstructuraSAP(lcOrigen, LcNroCliente, lcNroSucursal)
	*---------------------------------------------------------------------------------------------------------------	
	*-- DIEGO PIÑA - 28/03/2006 - Genera un XML para guardar los datos necesarios en la estructura de datos para SAP
	*===============================================================================================================
		LOCAL loRs, loRsArt, loRsSAPCab, loRsSAPDet, loRsFijo
		LOCAL loRes
		LOCAL lcXmlSAP, lcXmlIdb
		LOCAL lcIdTipoBocaCont, lnCC, lnRegionAdm, lcIdFuncionCont, lcNroContable, lcEstado
		Local LCXMLCC, LCESTRUCTURA, LNID
		
		If lcOrigen = ESTADO_TELEGRAMA &&("I")
			lcEstado = ESTADO_TELEGRAMA
		Else
			lcEstado = ESTADO_PENDIENTE_ENVIO &&("P")
		Endif

		IF this.IsOk			
			loRS 	 = This.Res.GetRS(This.NomTabla)
			loRsArt  = This.Res.GetRS("ComproTerArti")
			*loRsCont = This.Res.GetRS("Comprotertotalcont")
			** Alejandro Valente 20/09/2006
			** Aca traigo Iva Exento e Impuestos Internos
			loRsFijo = This.Res.GetRS("ComproTerArtiFijo")
		ENDIF

		*-- Tomo el idtipo del idbcontable y el CC del idb
		IF This.IsOk
			
			*-- En el cursor meto los dos idbs y hago el distinct para consultar la menor cantidad
			*-- de registros posibles
			CREATE CURSOR idb (idb int)
			SELECT idb 			
*!*					APPEND BLANK 
*!*					Replace idb with loRsCont.fields("idbcontable").value	
				APPEND BLANK
				Replace idb WITH loRs.fields("Idb").value
			SELECT DISTINCT idb FROM idb INTO CURSOR idb readwrite
*			SELECT DISTINCT idb as idbdesde, idb as idbhasta FROM idb INTO CURSOR idb readwrite
			
			*-- Armo el XML de los Idbs
			loRes = CREATEOBJECT("cres")
			loRes.ReqFormats = "TS.ATT"
			loRes.DefaultTableType = "C"
			LoRes.AddCursor("idb")
			lcXMLIdb = LoRes.save()
			LoRes = NULL
			USE IN idb

			*-- Llamo a servicio de MNL para traer los datos de los Idbs
			IF USED("CC")
				USE IN CC
			ENDIF
			*lcXmlCC = This.InvocarOtraAPP( , "MNL", "CC", "ListarxXmlIdb", lcXMLIdb, "idb")
			lcXmlCC = This.InvocarOtraAPP( , "MNL", "CC", "ListarFuncionxXml", lcXMLIdb, "idb")
			
			*-- Armo un cursor con los resultados
			lcEstructura = "Idb I, CC I, ccfunc C(1), nrocontable I"
			loRes = CREATEOBJECT("cres")
			loRes.ReqFormats = "DS.ADO"
			loRes.DefaultTableType = "C"
			loRes.SetTableDef (0, , ,'CC', lcEstructura)
			LoRes.Load(lcXmlCC)
			LoRes = NULL
			
			*-- Tomo los datos necesarios para cada idb
			IF USED("CC")
				IF RECCOUNT("CC") > 0
					SELECT CC
					SCAN
*!*							IF CC.idb = loRsCont.fields("idbcontable").value
*!*								*lcIdTipoBocaCont = CC.IdTipo
*!*								lcIdFuncionCont = CC.ccfunc
*!*							ENDIF
						IF cc.idb = loRs.fields("Idb").value
							lnCC = CC.CC && Se usa para armar el NroComprobante
							lcIdFuncionCont = CC.ccfunc
							lcNroContable = CC.NroContable
						endif
					ENDSCAN
				ENDIF
				USE IN CC
			ENDIF
		ENDIF
		
*!*			*-- Traigo la región administrativa
*!*			IF This.IsOk
*!*				CREATE CURSOR idb (idb int)
*!*				SELECT IDB 			
*!*				APPEND BLANK 
*!*				Replace idb with loRs.fields("idb").value			
*!*				
*!*				loRes = CREATEOBJECT("cres")
*!*				loRes.ReqFormats = "TS.ATT"
*!*				loRes.DefaultTableType = "C"
*!*				LoRes.AddCursor("idb")
*!*				lcXMLIdb = LoRes.save()
*!*				USE IN Idb
*!*				LoRes = NULL
*!*				lcXmlRegAdm = This.InvocarOtraAPP( , "MNL", "RegAdmin", "ListarxIdbXml", lcXMLIdb, "idb")
*!*			ENDIF
*!*			
*!*			IF This.IsOk
*!*				lcEstructura = "IDB I, IdEmpresa I, idRegionCom I, RegionComDescrip C(30), idRegionAdm N(8,2), RegionAdmDescrip C(30)"
*!*				
*!*				LoRes = CREATEOBJECT("Cres")
*!*				loRes.ReqFormats = "DS.ADO"
*!*				LoRes.DefaultTableType = "C"
*!*				LoRes.SetTableDef(0, , ,'idb', lcEstructura)
*!*				LoRes.Load(lcXmlRegAdm)
*!*				LoRes = NULL
*!*				
*!*				lnRegionAdm = idb.idregionadm
*!*				
*!*				USE IN idb
*!*			ENDIF

		IF This.IsOk
			LoRes = CREATEOBJECT("Cres")
			loRes.ReqFormats = "DS.ADO"
			
			With This.CrearNuevaEnt("SAPCompEnvioCAB", loRes)
				.NuevoCompleto()

				IF This.IsOk
					loRsSAPCab = loRes.getRs("SAPCompEnvioCAB")
					loRsSAPDet = loRes.getRs("SAPCompEnvioDET")
				ENDIF

				IF This.IsOk
					loRsSAPcab.Fields("NroSolicitud").Value		= "0"
					loRsSAPcab.Fields("Idb").Value				= loRs.fields("Idb").value
					loRsSAPcab.Fields("IdNumero").value			= loRs.Fields("IdFact").value
					loRsSAPcab.Fields("IdTipocomp").Value		= loRs.fields("IdTipoComp").value					
					loRsSAPcab.Fields("OrigenSolicitud").Value	= lcOrigen
					loRsSAPcab.Fields("IdEmpresa").Value		= loRs.fields("IdEmpresa").value
					loRsSAPcab.Fields("IdRegion").Value			= loRs.fields("IdRegion").value&&lnRegionAdm
					loRsSAPcab.Fields("TipoComp").Value			= loRs.fields("IdTipoComp").value
					loRsSAPcab.Fields("FhGeneracion").Value		= loRs.fields("FhGeneracion").value
					loRsSAPcab.Fields("NroComprobante").Value	= RIGHT("00" + LTRIM(STR(loRs.fields("IdTipoComp").value)),2) + RIGHT("0000" + LTRIM(STR(lnCC)),4) + RIGHT("00000000" + LTRIM(STR(loRs.Fields("IdFact").value)),8)
					loRsSAPcab.Fields("NroCliente").Value		= LcNroCliente
					loRsSAPcab.Fields("NroDocCliente").Value	= loRs.fields("NroDocumento").value
					loRsSAPcab.Fields("NroSucursal").Value		= lcNroSucursal
					*-- En el campo TipoBocaCont se enviará la función contable del cc.
*					loRsSAPcab.Fields("IdTipoBocaCont").Value	= lcIdTipoBocaCont
					loRsSAPcab.Fields("IdTipoBocaCont").Value	= lcIdFuncionCont
					loRsSAPcab.Fields("IdbContable").Value		= lcNroContable && loRs.fields("Idb").value && loRsCont.fields("idbcontable").value
					loRsSAPcab.Fields("Observaciones").Value	= LEFT(loRs.fields("Observaciones").value,132)
					loRsSAPcab.Fields("PrefijoREF").Value		= "0"
					loRsSAPcab.Fields("ComprobanteREF").Value	= "0"
					loRsSAPcab.Fields("TipoCompREF").Value		= "0"
					loRsSAPcab.Fields("Estado").Value			= lcEstado
				ENDIF
				
				IF This.IsOk
					loRsArt.MoveFirst
					Do While (Not loRsArt.Eof)
						loRsSAPDet.AddNew
						loRsSAPDet.Fields("NroSolicitud").Value		= "0"
						loRsSAPDet.fields("id").value				= loRsArt.fields("Id").value
						loRsSAPDet.fields("cantidad").value			= IIF(loRsArt.fields("cantidad").value = 0, loRsArt.fields("Kilos").value, loRsArt.fields("cantidad").value)
						loRsSAPDet.fields("costounitario").value	= IIF(loRs.Fields("idtipocompdet").Value = 287, loRsArt.Fields("CostoPrecio").value,loRsArt.fields("costounitario").value) &&Para Fact.Exp va el costoPrecio
						** Alejandro Valente 20/09/2006: 
						** Agrego Impuestos Internos e Iva Exento
						lnId = loRsArt.Fields("Id").Value
						loRsFijo.Filter = 'Id= ' + Transform(lnId)
						IF loRsFijo.RecordCount > 0
							loRsSAPDet.fields("impint").value		= loRsFijo.fields("impintimp").value
							loRsSAPDet.fields("ivaexento").value	= loRsFijo.fields("ivaexentoimp").value
						ENDIF
						loRsFijo.Filter = ""
						loRsArt.MoveNext
					ENDDO
				ENDIF

				IF This.IsOk
					loRsSAPcab.UpdateBatch
					loRsSAPdet.UpdateBatch
					lcXmlSAP = loRes.save()
					If .Err.Value <> 0
						This.Err.setnew( , .Err.Msg)
					ENDIF
				ENDIF
			ENDWITH
		ENDIF
		
		loRsSAPDet 	= NULL
		loRsSAPcab 	= NULL
		loRS 		= NULL
		loRSArt		= NULL
		loRsFijo	= NULL
		loRes		= NULL
		
		Return Iif(This.IsOk, lcXmlSAP, Null)
		
	ENDFUNC

	*===============================================================================================================
	Function PrepararMoviStock(lcPD)
	*---------------------------------------------------------------------------------------------------------------	
	*-- Modificado x Diego Piña: Especificación sacada de la reunión del día 7/11/2005 con el equipo de logística
	*===============================================================================================================
	Local loRS As ADODB.RecordSet
	Local loRsArt As ADODB.RecordSet
	LOCAL loRsFijo as ADODB.Recordset
	Local lcXmlNMS, lcXmlStock, loRes
	LOCAL lnIdb, lnId
	 
	If This.IsOk
		loRes 		= This.Global.GetResource()
		loRS 		= This.Res.GetRS("ComprobaTer")
		loRsArt 	= This.Res.GetRS("ComproTerArti")
		loRsFijo 	= This.Res.GetRS("ComproTerArtiFijo")
	ENDIF
	lnIdb = loRs.Fields("Idb").Value 
	
*!*		******************************
*!*		*-- Traigo si es PD o no el CC
*!*		IF This.IsOk
*!*			loResCC = CREATEOBJECT("CRES")
*!*			loResCC.ReqFormats = 'DS.ADO'
*!*			loResCC.DefaultTableType = 'C'
*!*			LoResCC.SetTableDef (0, , ,"CC", "idb I, PD c(1)")
*!*			lcXmlCC = This.InvocarOtraAPP( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)	
*!*			loResCC = NULL
*!*		ENDIF
*!*		
*!*		IF This.IsOk
*!*			SELECT CC
*!*			Count For Not Deleted() To lnTotalCC
*!*			IF lnTotalCC > 0
*!*				SELECT CC
*!*				lcPD = CC.PD
*!*			ENdif
*!*		ENDIF
*!*		*-- FIN Traigo si es PD o no el CC
*!*		***********************************
	
	


	****************
	*-- MoviStock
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
			lnId = loRsArt.Fields("Id").Value
			loRsFijo.Filter = 'Id= ' + Transform(lnId)
						
			Select MoviStock
			Append Blank
			Replace fecha 			With	loRS.Fields("FhGeneracion").Value
			Replace idtipocompdet 	With	loRS.Fields("IdTipoCompDet").Value
			Replace idbi 			With	loRS.Fields("Idb").Value
			*!* Si es NC hace el ingreso de mercadería
			IF loRS.Fields("IdTipoCompDet").Value = 146 OR loRS.Fields("IdTipoCompDet").Value = 147 OR loRS.Fields("IdTipoCompDet").Value = 148
				Replace idstockd 		With	0
				Replace idstockh 		With	8
			else
				Replace idstockd 		With	1
				Replace idstockh 		With	8
			ENDIF
			Replace Idb 			With	loRS.Fields("Idb").Value			
			Replace idmov 			With	loRS.Fields("IdFact").Value
			Replace prefijo 		With	Int(Val(loRS.Fields("Prefijo").Value))				
			
			*-- Se completa en el t_insertar

			Replace nrocomprobante 	With	NULL
			
			*-- Si es PD se completa el scanning y el uxb
			*-- Si no es PD el scanning va en blanco y el uxb con 1
			Replace Id 				With	loRsArt.Fields("Id").Value
			IF lcPD = 'S'
				Replace scanning 	With	loRsArt.Fields("Scanning").Value && Si es PD, sino ""
				Replace uxb 		With	loRsArt.Fields("Uxb").Value && Si es PD, sino 1
			ELSE
				Replace scanning 	With	""
				Replace uxb 		With	1
			ENDIF
						
			&& Si el artículo es pesable y no ing. piezas, ponés tu campo KILOS en stock.cantidad y 0 en stock.unidades.
			&& Si el artículo es pesable e ingpiezas, ponés tu campo KILOS en stock.cantidad y tu campo CANTIDAD en stock.unidades.
			&& Si el artículo es no pesable y no ingpiezas, ni idea.. Creo que no se puede dar este caso.. Pero en todo caso cargaría el tu campo CANTIDAD o UNIDADES (lo tienen q definir uds) en stock.cantidad, y stock.unidades = 0
			&& Si el artículo es no pesable e ing piezas, tu campo CANTIDAD lo cargás en stock.Cantidad, y stock.unidades = 0.
			IF loRsArt.Fields("Kilos").Value > 0 && Es pesable
				Replace cantidad 	With	loRsArt.Fields("Kilos").Value
			ELSE
				Replace cantidad 	With	loRsArt.Fields("Cantidad").Value
			ENDIF
			
			Replace unidades		WITH	0

			Replace motivo 			With	'G'
			&& En el campo CostoPrecio de ComprobaTerArti se guarda el CostoPrecio el cual
			&& es el costo de reposición.
			Replace costorep		With	loRsArt.Fields("CostoPrecio").Value &&+ loRsFijo.Fields("impintimpbase").Value + loRsFijo.Fields("ivaexentoimpbase").Value
			
			loRsFijo.Filter = ""
			loRsArt.MoveNext
		ENDDO
		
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


*================================================================================
	FUNCTION ControlStock(lcXml, lnIdb, lcPD)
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
		loResAux.SetTableDef(0, , ,'ArticulosStock', 'Idb I, Id I, Scanning c(20), UxB I, CantStock N(15,3)')&&Trello 2214 - M.Yoo - 23/05/2022 FAC - F.Exportación - Kilos sin decimales
		loResAux.ReqFormats = 'TS.ATT'
		loResAux.DefaultTableType = 'C'
		
		If This.IsOk
			*-- Listo el stock de los artículos
			This.InvocarOtraAPP(LoResAux, "SGL", "Stock", "ListarxidbIdScUxbxXML", lnIdb, lcPD, lcXMLArts, lcTagXMLArts)
			If This.IsOk
			
		
				*--Recorro los artículos e intento buscar su correspondiente stock (puede no venir si no está en la tabla)
				SELECT ComproTerArti
				SCAN
					SELECT ArticulosStock
					LOCATE FOR id = ComproTerArti.id && AND scanning = ComproTerArti.scanning AND UxB = ComproTerArti.UxB
					IF FOUND()
						*-- Si lo encontró pero la cantidad es menor a la ingresada, agrega el artículo al mensaje

						IF ComproTerArti.Kilos > 0
							IF ComproTerArti.Kilos > ArticulosStock.cantStock
								lclogerror = lclogerror + "El Stock es Insuficiente para el Art.- scanning " + ALLTRIM(ComproTerArti.scanning) + " - UxB " + alltrim(STR(ComproTerArti.uxb)) + " - Stock = " + ALLTRIM(STR(ArticulosStock.cantStock)) + CHR(13)
							ENDIF
						ELSE
							IF ComproTerArti.Cantidad > ArticulosStock.cantStock
								lclogerror = lclogerror + "El Stock es Insuficiente para el Art.- scanning " + ALLTRIM(ComproTerArti.scanning) + " - UxB " + alltrim(STR(ComproTerArti.uxb)) + " - Stock = " + ALLTRIM(STR(ArticulosStock.cantStock)) + CHR(13)
							ENDIF
						ENDIF
					ELSE
						*-- Si no lo encontró agrega el artículo al mensaje
						lclogerror = lclogerror + "El Stock es Insuficiente para el Art.- scanning " + ALLTRIM(ComproTerArti.scanning) + " - UxB " + alltrim(STR(ComproTerArti.uxb)) + " - Stock = 0" + CHR(13)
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
ENDFUNC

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
ENDFUNC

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
*--			This.prepararvalorizacion()
		Endif
		If This.IsOk
			lcXmlStock = This.PrepararMoviStock()
		Endif
	Endif

	Return Iif(This.IsOk, lcXmlStock, '')
Endfunc
*===================================================================

*===================================================================
	Function i_prepararvalorizacion(lcXmlArticulos)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
	* Diego Piña - 26/12/2005
	* Valoriza los artículos que se pasan en el xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 

	Local lcRet
	Local lcxmlscanuxb, lctagxmlscanuxb, lcxmlidarti, lctagxmlidarti
	Local lcxmlprovidp, lctagxmlprovidp, lcxmlmoneda, lctagxmlmoneda
	Local lovaloriza, loresaux
	Local clocate
	Local loRsArt As ADODB.RecordSet
	Local loRS As ADODB.RecordSet
	LOCAL lcXmlReturn

	If This.XmlToRes(lcXmlArticulos)
*--		This.PrepararSubEnt()
	EndIf 

	This.CodigoPais = "ARG"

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
		loresaux.ReqFormats = 'DS.ADO'
		*-----------------------------------------------------------------
		*!*		Prepara el cursor con los id's y precio de venta
		*-----------------------------------------------------------------
		If This.IsOk
			Create Cursor ArtiPV(Id I, precioventa Y )
			Select ArtiPV
			With loRsArt
				If .RecordCount > 0
					.MoveFirst
					Do While Not loRsArt.Eof
						Append Blank
						Replace Id With .Fields("Id").Value
						Replace PrecioVenta WITH .Fields("CostoPrecio").Value
						.MoveNext
					Enddo
				Endif
			Endwith
			loresaux.AddCursor('ArtiPV')
			lcxmlartiPV = loresaux.Save('ArtiPV')
			lctagxmlartiPV = "ArtiPV"
		Endif
		*-----------------------------------------------------------------


		Create Cursor providp(idp I)
		loRS = This.Res.GetRS("ComprobaTer")
		Select providp
		Append Blank
		Replace idp With loRS.Fields("IdCliente").Value
		loresaux.AddCursor('ProvIdp')
		lcxmlprovidp = loresaux.Save('ProvIdp')
		lctagxmlprovidp = "ProvIdp"
	ENDIF
	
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
		lovaloriza.PreValorizar( This.CodigoPais, loRS.Fields("idempresa").Value, loRS.Fields("idregion").Value, ;
							lcxmlscanuxb, lctagxmlscanuxb, lcxmlidarti, lctagxmlidarti, .F., lcxmlprovidp, lcxmlmoneda, lcxmlartiPV, lctagxmlartiPV )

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

	Return IIF(this.isok, this.res.save(), NULL)
Endfunc


*===================================================================
Function t_Insertar(lcXml, lcXmlSAP, lcXmlStock, lcXMLRemito)
*===================================================================
* Inserta la entidad cuyos datos (no updategram) se especifican
* (uno o más registros)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
		Local lcXmlStockN, lcXmlSAP
		Local lcRet
		Local lcRetorno 

*--		this.NomEntidad = "FACComprobaTer"

		lcRet = Null

*--		ForzarSubEnt = "ComproTerArti" &&, ComproTerTotal, ComproTerDoc , ComproTerMotivo , Comprotertotalcont"

		
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			This.revalidar(betipovalinse)
		Endif

		*-- Se fuerza el nombre de la tabla de cabecera
*--		This.NomTabla = "ComprobaTer"


		If This.IsOk
			With This.Res.GetRS(This.NomTabla)
			
				If .RecordCount > 0
					lnIdTipoCompDet = .Fields("IdTipoCompDet").Value
					lnPrefijo		= .Fields("Prefijo").Value

					*--Solo para disco
					If .Fields("IdEmpresa").value = 1
						If Not Empty(lnPrefijo)
*!*							lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
							lnNumLegal = 0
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

		IF This.IsOk
			This.ProcEjecutarRet("InsertarRemitos", lcXMLRemito, "auxRem")
		EndIf

	*-- grabo el asiento
*!*			If This.IsOk And Not Empty(lcXmlAsiento) And Not Empty(lnPrefijo)
*!*				With This.CrearNuevaEnt("ASCAsiento")
*!*					.InsertarAsientos(lcXmlAsiento)
*!*					If Not .IsOk
*!*						This.Err.SetFrom( .Err, .Err.Value)
*!*					Endif
*!*				Endwith
*!*			Endif


	*-- Grabo estructura SAP
		If This.IsOk
			With This.CrearNuevaEnt("SAPCompEnvioCAB") 
				.InsertarN(lcXmlSAP)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			Endwith
		Endif

	*-- actualizo el stock si corresponde
		If This.IsOk And Not Empty(lcXmlStock)
			If This.XmlToRes(lcXmlStock)
*!*					With This.Res.GetRS("MoviStock")
*!*						If .RecordCount > 0
*!*							.MoveFirst
*!*							Do While Not .Eof
*!*								.Fields("NroComprobante").Value = Null
*!*								.MoveNext
*!*							Enddo
*!*							.updatebatch
*!*							.MoveFirst
*!*						Endif
*!*					Endwith
			Endif
			If This.IsOk
				This.Res.ReqFormats = 'TS.ATT'
				lcXmlStockN = This.Res.Save("MoviStock")
			Endif
			If This.IsOk And Not Empty(lcXmlStockN)
				This.InvocarOtraAPP( , "SGL", "MoviStock", "Insertar", lcXmlStockN, "MoviStock")
				If Not This.IsOk
					This.Err.SetFrom( This.Err, This.Err.Value)
				Endif
			Else
				This.Err.setnew( , "No se pudo generar el Xml para el movimmiento de stock" )
			Endif
		Endif

*!*			If This.IsOk
*!*				If This.Res.IsTable("CtaCteCliente")
*!*					Local loRsCtaCte
*!*						*--Actualizo si es que corresponde
*!*						
*!*						If This.IsOk
*!*							This.Res.ReqFormats = 'DS.ADO'
*!*							loRsCtaCte = this.res.getrs("CtaCteCliente")	
*!*	*!*						loRsCtaCte.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),4,"0") + Padl(ALLTRIM(Str(lnNumLegal)), 8, "0" )
*!*							loRsCtaCte.Fields("NroCompExt").Value = "0"
*!*							lcXmlCtaCte = This.Res.Save("CtaCteCliente")	
*!*						
*!*							*--Inserto en la CtaCte	
*!*							If This.isOk
*!*								With This.CrearNuevaEnt('CtaCteCliente')
*!*									.i_Insertar(lcXmlCtaCte)
*!*									If Not.IsOk
*!*										This.Err.SetFrom(.Err)
*!*									Endif
*!*								EndWith
*!*							Endif
*!*						Endif
*!*					loRsCtaCte = Null
*!*				Endif
*!*			ENDIF
		
		lcRetorno =" "
		IF !EMPTY(lnNumLegal)
			lcRetorno = ALLTRIM(lnPrefijo) + "-" + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )
		ENDIF
		
		Return IIF(This.IsOk , lcRetorno , NUll)
	ENDFUNC
	
*===================================================================
Function i_ListarIdbs(lnIdb, lcOrigen, lcEstado)
*===================================================================
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Lee los Idbs cargados para facturar a terceros. 
	* Si no se le pasa algún parámetro, no se aplicará ningun filtro con
	* respecto a ese parámetro.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lcXml
	
	This.Res.reqFormats = 'TS.ATT'
	IF !this.ProcListar("ListarIdbs", lnIdb, lcOrigen, lcEstado)
		This.Err.SetFrom( This.Err, This.Err.Value)
	ELSE
		lcXml = This.Res.Save()
	ENdif

	Return Iif(This.IsOk, lcXml, '')
Endfunc
*===================================================================

*===================================================================
Function i_PrepararTelegrama(lcXmlTelegrama, Interfaz, Tracking_ID)
*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcScanmal
*===================================================================
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Alejandro Valente 01/03/2007
	* Prepara el telegrama para grabarlo como sugerencia.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local 	loRes, loResAux, lcIdbOri, lcIdbDes, lnIdbOri, lnIdbDes, ;
				lcPrefijoImp, lcCai, lnNumCai, ldFhHastaCAI, lcXmlScannings, ;
				lcEsPDDEs, loResCC, lnIdEmpresaOri, lnIdRegionOri, lnIdEmpresaDes, lnIdRegionDes,;
				lnPrefijo, lnIdStockD, lcXmlScanUxb, lcXml,	lnIdTipoCompdet, lcSistema, ldFecha, lcXml, ;
				lcFechaCai, lcFecha, ldFechaCai, lcMsgCab, lcTipoImputacion, lcXmlCliRel, lcXmlCliente, ;
				lcIdPais, lnIdCliente, IdSucursal, lcNroTransferencia, lNroDocCliente, lnNroCliente, lcXmlSucursal, lnNroSucursal
				
		Local LCSCANMAL, LCXMLSECSECC, LCXMLSSXCC, LCRET, lnCostoPrecio, lnIvaCompra, lnImpuestoInterno, ;
				lnMargen, lnMargenImpInt
		Local LNIDSUCURSAL, LCXMLIDS, LNIDINT, LCTAGIDs, LCXMLCOSTOS, LCESTRUCTURA, lnCantidadArti, lnCantidadMaxima
		Local lcScanmal

		*!*	Inicializo variables
		lcMsgCab = ""
		lcNroTransferencia = ""
		lnIdEmpresaOri = 0
		lnIdRegionOri = 0
		lcTipoImputacion = ''
		lNroDocCliente = null
		lnNroCliente = 0
		lnNroSucursal = 0
		lnCantidadArti = 0
		lnCantidadMaxima = 0

		If This.IsOk
			This.i_NuevoCompleto()
		EndIf

		If This.IsOk
			loRes = This.GlobaL.GetResource()
			loRes.DefaultTableType = 'C'
			If Used(This.NOMENTIDAD)
				USE In (This.NomEntidad)
			EndIf
			loRes.Load(This.Res.Save())
		EndIf

		If This.IsOk
			*-- Creo un res nuevo para cargar la Interfaz
			*-- Llamo al Método de la clase con el Xml que me genera 
			*-- los cursores
			*-- parsea el XML a un DOM (no genera tablas ni RS)
			If not This.Res.LoadAny(lcXmlTelegrama)
				This.Err.SetFrom( This.Res.Err)
			EndIf
		Endif

		*-- Genero los cursores de cabecera y detalle del telegrama por cada tabla contenida en el XML
		IF This.IsOk
			If not This.Res.NodeToCursor("//cabecera", "WkCab",; 
				"Schemas\faccomprobaterarti_telegrama_cab.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf
		Endif

		IF This.IsOk
			If not This.Res.NodeToCursor("//detalle", "WkDet",; 
				"Schemas\faccomprobaterarti_telegrama_det.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf
		Endif

		*-- Obtengo el sistema emisor del telegrama
		If This.IsOk			
			lcSistema = Upper(Alltrim(WkCab.AudiNombre))
			lcIdPais = WkCab.IdPais
			lcNroTransferencia = Upper(Alltrim(STR(WkCab.NroTransferencia)))
		EndIf

		If This.IsOk
			*-- convierte los scanning para sacar los 0 de adelante
			Update WkDet  ;
			set Scanning = Alltrim(Transform(Val(scanning)))
		EndIf
			
		*-------------------------------------------
		*-- Comienzo de Validaciones
		*-------------------------------------------

		*-- Valido que el sistema emisor del telegrama sea SLL
		If This.IsOk
			If not InList(lcSistema,'SLL')
				This.Err.SetNew('Campo AudiNombre Inválido.')
			EndIf
		EndIf

		*-- Obtengo el IdTipoCompDet
		*!*	Se hardcodea porque el cliente siempre es Jumbo por ende siempre va a ser fact. "A" e ir a buscar la condición 
		*!*	impositiva del cliente no es performante
		If This.IsOk
			lnIdTipoCompDet = TIPOCOMPDETFACTURAS_A		&& 47
		EndIf

		*-- Valido que la Fecha del Comprobante no llegue vacía
		If This.IsOk
			lcFecha = WkCab.Fecha

			If Empty(Val(lcFecha))
				This.Err.SetNew(2,'La Fecha no puede estar vacía.')
			Else
				ldFecha    = Date(Val(Left(lcFecha,4)),Val(Substr(lcFecha,5,2)),Val(Right(lcFecha,2)))
			EndIf

			If This.IsOk
				*-- Verifico que la fecha de CAI no llegue vacía
				lcFechaCai = WkCab.FhHastaCai
				If Empty(lcFechaCai) Or Nvl(Val(lcFechaCai), 0) = 0
					This.Err.SetNew(2,'La Fecha del CAI no puede estar Vacía.')
				Else
					ldFechaCai = Date(Val(Left(lcFechaCai,4)),Val(Substr(lcFechaCai,5,2)),Val(Right(lcFechaCai,2)))
				EndIf
			EndIf
		EndIf
				
		*-- Armo mensaje para informar los resultados del proceso
		If This.IsOk
			lcMsgCab = Iif(!Empty(WkCab.NroTransferencia),'Telegrama Nro. '+ Alltrim(Str(WkCab.NroTransferencia)) + Chr(13),'') + ;
			   'CC Origen '+ Alltrim(Str(WkCab.CCOrigen)) + Chr(13) +; 
			   'CC Destino '+ Alltrim(Str(WkCab.CCDestino)) + Chr(13)
		EndIf

		*-- Validaciones de la Cabecera
		*-------------------------------------------
		
		*-- Creo un Resource para Recuperar la Info de los Locales
		If This.IsOk
			loResCC = This.Global.GetResource()
			loResCC.DefaultTableType = 'C'
			loREsCC.SetReqFormats('TS.ATT')
			loRes.SetTableDef('CC',,,'CC','Idb I, IdEmpresa I, IdRegion I, IdTipo C(1), Estado C(1), PD C(1)')
			Create Cursor CC (Idb I, IdEmpresa I, IdRegion I, IdTipo C(1), Estado C(1), PD c(1), CC I)
		EndIf
		
		*-- Valido que el Idb Origen exista
		If This.IsOk
			lcIdbOri = This.Invocarotraapp(,'MNL','CC','ExisteCC',WkCab.CcOrigen)
			If This.IsOk
				If not Empty(Val(lcIdbOri))
					lnIdbOri = Val(lcIdbOri)
				Else
					This.Err.SetNew(2,lcMsgCab + 'CC Origen Inexistente')
				EndIf
			EndIf
		EndIf

		*-- Levanto los Datos del IdbOrigen y valido que sea un PD y que esté activo
		If This.IsOk
			This.InvocarOtraApp(loResCC, 'MNL', 'CC', 'LeerxIdb', lnIdBOri)
			If This.IsOk
				If CC.PD = 'N'
					This.Err.SetNew(2, lcMsgCab + 'El CC Origen no es un PD')
				Else
					If CC.Estado = 'I'
						This.Err.SetNew(2, lcMsgCab + 'El CC Origen esta Inactivo')
					Else
						lnIdEmpresaOri = CC.IdEmpresa
						lnIdRegionOri  = CC.IdRegion
					EndIf					
				EndIf
			EndIf
		EndIf

		*-- Valido que el Idb Destino exista
		If This.IsOk
			If lnIdTipoCompDet <> 3
				lcIdbDes = This.Invocarotraapp(,'MNL','CC','ExisteCC',WkCab.CcDestino)
				If This.IsOk
					If Not Empty(Val(lcIdbDes))
						lnIdbDes = Val(lcIdbDes)
					Else
						This.Err.SetNew(2,lcMsgCab + 'CC Destino Inexistente')
					EndIf
				EndIf
			Else
				lnIdbDes = WkCab.CcDestino
			EndIf
		EndIf

		*-- Levanto los Datos del IdbDestino
		If This.IsOk
			This.InvocarOtraApp(loResCC, 'MNL', 'CC', 'LeerxIdb', lnIdBDes)

			If This.IsOk
				lnIdEmpresaDes = CC.IdEmpresa
				lnIdRegionDes = CC.IdRegion
				lcEsPDDEs = CC.PD
			EndIf			
		EndIf

		*-- Obtengo datos de los Artículos de la transferencia
		*-- y verifica que tengan los datos logísticos completos
		If This.IsOk
			loResAux = This.gloBAL.GetResource()
			loResAux.DefaultTableType = 'C'
			loResAux.SetReqFormats('TS.ATT')
			loResAux.SetTableDef('artiscanuxb',,,'artiscanuxb','Id I, Scanning C(20), Uxb I, IdArticulo C(8), Pesable C(1), IngresoPiezas C(1), idtipoArticulo C(1), consignacion C(1)')
			Create Cursor artiscanuxb (Id I, Scanning C(20), Uxb I, IdArticulo C(8), Pesable C(1), IngresoPiezas C(1), idtipoArticulo C(1), consignacion C(1)) 
			
			Select distinct scanning From WkDet Into Cursor ArtiScannings
			loResAux.AddCursor('ArtiScannings')
			If Not loResAux.IsOk
				This.Err.SetFrom(loResAux.Err, loResAux.Err.Value)
			EndIf

			If This.IsOk
				lcXmlScannings = loResAux.Save('ArtiScannings')
			EndIf

			If This.IsOk
				This.InvocarOtraApp(loResAux,'MNA','AtributoBusqueda','ListarIdUxbXPdSca',lnIdbOri,lcXmlScannings,'ArtiScannings')
			EndIf

			If This.IsOk
				*-- Verifica que tengan los datos logísticos completos
				If Reccount('ArtiScannings') # Reccount('artiscanuxb')
					Select scanning from ArtiScannings ;
					Where Alltrim(Scanning) not In (Select Alltrim(scanning) From artiscanuxb) ;
					Into Cursor ScanMal
					lcScanMal = ''
					Scan
						lcScanMal = lcScanMal + Alltrim(Scanning)+', '
					EndScan
					This.Err.SetNew(2,lcMsgCab + 'Datos logísticos incompletos. Los artículos son:' + lcScanMal)
				EndIf
			EndIf
		EndIf

		*!*	Saco los artículos que son unidades logísticas
		If This.Isok
			Select * From artiscanuxb Where idTipoArticulo # 'E' Into Cursor artiscanuxb ReadWrite
		Endif

		*-- Para el caso de SLL busca si hay artículos que no son de consumo y que no sean las unidades logísticas
		*-- si no encuentro --> Se toma como una imputación contable de artículos de Consumo
*!*			IF This.IsOk
*!*				Select artiscanuxb
*!*				Locate For idTipoArticulo # 'C' and idTipoArticulo # 'E'
*!*				If Not Found()
*!*					*-- Como es imputación contable de consumo saco las unidades logísticas
*!*					Select * From artiscanuxb Where idTipoArticulo # 'E';
*!*					Into Cursor artiscanuxb ReadWrite

*!*					If _Tally = 0				
*!*						This.Err.SetNew(2, lcMsgCab + 'No se pueden transferir solo Unidades Logísticas dentro de una Transferencia del SLL.')
*!*					EndIf
*!*					
*!*					*-- Seteo el Idtipocompdet como 199
*!*					lnIdTipocompdet = 199
*!*					lcTipoImputacion = 'CONSUMO'
*!*				EndIf
*!*			Endif

		*-- Valido que la Fecha de Imputación no sea Menor a la del último Cierre Contable
		If This.IsOk
			Local loRsFechaContable
			loRsFechaContable = This.GloBAL.GetResource()
			loRsFechaContable.DefaultTableType = 'C'
			This.InVocarotraapp(loRsFechaContable, "CIE","FechaContable","Leer", lnIdbOri, 1)
			If This.IsOk
				If Reccount('FechaContable') = 0
					This.Err.SetNew(2,lcMsgCab+'No existe la última fecha de cierre para Transferencias para este CC.')
				Else
					If FechaContable.Fecha >= ldFecha
						This.Err.SetNew(2,lcMsgCab+'La Fecha de la Transferencia: '+Dtoc(ldfecha)+' , debe ser mayor a la del último cierre contable ('+Dtoc(FechaContable.Fecha)+').')
					EndIf
				EndIf
			EndIf
			loRsFechaContable = Null
		EndIf
				
		*-- Valido que el Prefijo que viene en el Telegrama corresponda al CC de Origen
		If This.IsOk			
			lcPrefijoImp = This.invocarotraapp(,'MNO','Comprobante', 'ObtenerPrefijoIMP', WkCab.IdPais, lnIdbOri, 'N', 'N')
			If This.isok	
				If not Val(lcPrefijoImp) = WkCab.Prefijo
					This.Err.SetNew(2,lcMsgCab + 'El Prefijo ' + Alltrim(Str(WkCab.Prefijo)) + ' no corresponde al CC Origen.')
				EndIf
			EndIf
		EndIf

		*-- Valido el Cai
*!*			If This.IsOk
*!*				lcCai = This.invocarotraapp ( , 'MNL', 'CCImp', 'ValidarVigencia', lnIdbOri, lnIdTipoCompDet, 'A', ldFechaCai)
*!*				If This.isok	
*!*					If not Empty(lcCai)
*!*						*-- Descompongo en N° CAI y Fecha Hasta CAI.
*!*						lnNumCai = Val(Substr(lcCai, 1, At('*',lcCai)-1))
*!*						ldFhHastaCAI = CtoD(Substr(lcCai, At('*',lcCai)+1))
*!*						If not Alltrim(Transform(lnNumCai)) == Alltrim(Transform(WkCab.Cai)) Or not ldFhHastaCai == ldFechaCai
*!*							This.Err.SetNew(2,lcMsgCab + Alltrim(Transform(WkCab.Cai))+' - '+ Dtoc(ldFechaCai)+'. CAI Inexistente o el Nro. de CAI no Corresponde con la Fecha de Vencimiento.')
*!*						EndIf
*!*					Else
*!*						This.Err.SetNew(2,lcMsgCab + Alltrim(Transform(WkCab.Cai))+' - '+ Dtoc(ldFechaCai)+'. CAI o Fecha Hasta del CAI Inválidos.')
*!*					EndIf
*!*				EndIf
*!*			EndIf

		*-- Fin Validaciones Cabecera
		*-----------------------------------

		*!* Obtengo el Id del cliente desde la tabla de relación Cliente / Cc
		If This.IsOk
			With This.CrearNuevaEnt('FacComprobaTer')
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					*!*	Busco el cliente en la tabla relacionada por CCDestino en vez de CCOrigen
*					lcXmlCliRel = .i_LeerClientexCc(WkCab.CCOrigen)
					lcXmlCliRel = .i_LeerClientexCc(WkCab.CCDestino)
				Endif
			Endwith
		Endif
		If This.IsOk
			loRes= This.Global.GetResource()
			With loRes
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.SetTableDef(0, , , "RelCliCC", ;
				 "Idb I, Cc I, IdCliente I, IdSucursal I")
				.Load(lcXmlCliRel)
				.Reset()
			EndWith

			If This.IsOk
				If Reccount("RelCliCC") = 0
					lnIdCliente = 0
					lnIdSucursal = 0
					This.Err.SetNew(2,lcMsgCab + 'No se encontraron datos de la relación Cliente / Cc')
				Else
					lnIdCliente = RelCliCC.IdCliente
					lnIdSucursal = RelCliCC.IdSucursal
				EndIf
			Endif
		Endif

		*!*	Obtengo el CUIT del Cliente
		If This.IsOk
			lcXmlCliente = This.InvocarOtraAPP( , "MNC", "Cliente", "ListarDatosFacServ", lnIdCliente, lnIdSucursal)
		Endif

		If This.IsOk
			With loRes
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.SetTableDef(0, , , "Clientes", ;
				 "IdCliente I, NroDocumento N(20), NroCliente I") 
				.Load(lcXmlCliente)
				.Reset()
			EndWith

			If This.IsOk
				If Reccount("Clientes") > 0
					lNroDocCliente = ALLTRIM(STR(Clientes.NroDocumento,11))
					lnNroCliente = Clientes.NroCliente
				Else
					This.Err.SetNew(-10," Número de Cuit Inexistente" )
				EndIf
			Endif
		Endif

		*------------------------------------
		*-- Reemplazo Valores en la Cabecera
		*------------------------------------
		If This.IsOk

			Select (This.NomEntidad)
			Replace Idb With lnIdbOri, ;
					IdTipoCompDet With lnIdTipoCompDet,;
					IdTipoComp With TIPOCOMPFACTURAS,;
					IdFact With 0, Idtipocompr With 0, Idbr With 0, Idfactr With 0,;
					IdEmpresa With lnIdEmpresaOri, IdRegion With lnIdRegionOri, ;
					NroFactura With 0,; 
				    Prefijo With NULL, ;
				    FhGeneracion With ldFecha,;
				    FhImpcontable With ldFecha,;
					emision With '', ;
				    paginas With 1, ;
				    Estado With ESTADO_TELEGRAMA, ;
					Responsable With "Telegrama Jumbo", ;
					IdCliente WITH RelCliCC.IdCliente, ;
					IdSucursal WITH RelCliCC.IdSucursal, ;
					TipoCobro WITH 'P', TipoCancel WITH 'C',;
					FhIniActEmp WITH {}, ;
					MontoPendiente WITH 0, ;
					MontoOriginal WITH 0, ;
					Origen WITH NULL, ;
					Observaciones WITH PADL(wkcab.ccdestino,4,"0") + " - " + PADL(lcPrefijoImp,this.lnLongPrefijo ,"0") + PADL(lcNroTransferencia,8,"0"), ;
					Nombre WITH NULL, ;
					Calle WITH NULL, ;
					Nro WITH NULL, ;
					Piso WITH NULL, ;
					Dto WITH NULL, ;
					NroDocumento WITH lNroDocCliente, ;
					IngBrutosEmp WITH NULL, ;
					ImpInternosEmp WITH NULL, ;
					FhIniActEmp WITH CTOD("30/12/1899"), ;
					FhVtoCaiEmp WITH CTOD("30/12/1899")
		EndIf

		*-- Validaciones del Detalle
		*---------------------------------

		*-- Genero un Cursor con los Scannings del Detalle
		If This.IsOk
			loResAux.SetTableDef('Transaccionables',,,'Transaccionables','Id I')
			Create Cursor Transaccionables (Id I)
			loResAux.SetTableDef('Roles',,,'Roles','Id I')
			Create Cursor Roles (Id I)
			loResAux.SetTableDef('Activo',,,'Activo','Id I')
			Create Cursor Activo (Id I) 
			loResAux.SetTableDef('Costos',,,'Costos','Id I, CostoPrecio Y')
			Create Cursor Costos (Id I, CostoPrecio Y)
			loResAux.SetTableDef('SSxCC', , ,'SSxCC','SS C(2), Existe C(1), Cantidad I')
			Create Cursor SSxCC (SS C(2), Existe C(1), Cantidad I)
			loResAux.SetTableDef('VIGENTES',,,'VIGENTES','IdbCD I, Id I, Idp I, Division I')
			loResAux.SetTableDef('EnvEsq',,,'EnvEsq','Id I, IdRel I')

			Select Id From artiscanuxb group by id Into Cursor ids
			loResAux.AddCursor('ids')
			If not loResAux.IsOk
				This.Err.SetFrom(loResAux.Err, loResAux.Err.Value)
			EndIf
			If This.IsOk
				lcXmlIds = loResAux.Save('ids')
				lcXmlScanUxb = loResAux.Save('artiscanuxb')
			EndIf
		EndIf
		
		*-- Valido que los Artículos sean transaccionables en el origen
		*-- y verifico roles o centralizados según sea PD o SM el Destino
		If This.IsOk
			If lcEsPDDEs = 'N'
				If This.IsOk
					*-- Verifico Transaccionables en origen y destino
					*-- Valido transaccionables nada más que en el origen por eso le
					*-- paso  dos veces el origen

					This.InvocarOtraApp(loResAux,'MNA','AtributoBusqueda','ListarIdxOriDe',lnIdEmpresaOri,lnIdRegionOri, lnIdEmpresaDes, lnIdRegionDes, lcXmlIds,'ids')

					If This.IsOk
						If Reccount('ids') # Reccount('Transaccionables')
							Select scanning from artiscanuxb ;
							Where Id not In (Select Id From Transaccionables) ;
							Into Cursor ScanMal
							lcScanMal = ''
							Scan
								lcScanMal = lcScanMal + Alltrim(Scanning)+', '
							EndScan
							This.Err.SetNew(2,lcMsgCab + 'Artículos no transaccionables. Los artículos son:' + lcScanMal)
						Else
							USE In Transaccionables
						EndIf
					EndIf
				EndIf

				If This.IsOk
					*-- Chequeo que el origen Administre stock para todos los sectores secciones del Ajuste
					Select Distinct Left(IdArticulo,2) As ss From artiscanuxb Into Cursor SecSecc
					loResAux.AddCursor('SecSecc')
					lcXmlSecSecc = loResAux.Save('SecSecc')
					lcXmlSSxCC = This.InvocarOtraAPP( loResAux, "SGL", "SSxCC", "ListarxSSOriDest", lnIdbOri,lnIdbDes,lcXmlSecSecc,'SecSecc')
					If This.Isok
						loResAux.Load(lcXmlSSxCC)
					Else
						This.Err.SetNew(This.Err.Value, lcMsgCab + This.Err.Msg)
					EndIf
*!*						With This.CrearNuevaEnt('SSxCC')
*!*							lcXmlSSxCC = .ListarxSSOriDest(lnIdbOri,lnIdbDes,lcXmlSecSecc,'SecSecc')
*!*							If not .IsOk
*!*								This.Err.SetNew(.Err.Value, lcMsgCab + .Err.Msg)
*!*							Else
*!*								loResAux.Load(lcXmlSSxCC)
*!*							EndIf
*!*						EndWith
					If This.IsOk
						Select scanning From artiscanuxb where Left(idarticulo,2) In ;
						(Select Ss from SSxCC where Existe = 'S' and Cantidad # 2) ;
						Into Cursor ScanMal
						If Reccount('ScanMal') > 0
							lcScanMal = ''
							Scan
								lcScanMal = lcScanMal + Alltrim(Scanning)+', '
							EndScan
							This.Err.SetNew(2,lcMsgCab + 'Artículos cuyo stock no es administrado por el CC Origen de la Transferencia. Los artículos son:' + lcScanMal)
						Else
							USE In SecSecc
							USE In SSxCC
						EndIf
						USE In ScanMal
					EndIf
				ENDIF
			EndIf
		EndIf		
 
		*-----------------------------------
		*!*	Reemplazo valores en el detalle
		*-----------------------------------
		If This.IsOk
			lnIdStockD = 1
			Select (This.NomEntidad)
			lnPrefijo = Prefijo

		*!*	Modificado 06/06/07 Sumarizo cantidades por si se repite el mismo scanning y verifico si es pesable 
		*!*	para ver de donde obtengo la cantidad
			Select TIPOCOMPFACTURAS as IdTipoComp, lnIdbOri As idb, 0 as IdFact, a.Id, ;
				0000000000 as IdInt, a.scanning, uxb, Left(IdArticulo,2) As ss, ;
				IIF(a.pesable == 'S', ROUND(sum(b.kilos),REDONDEO_ART_SAP), ROUND(sum(b.cantidad),REDONDEO_ART_SAP)) as Cantidad, ;
				IIF(a.pesable == 'S', ROUND(sum(b.kilos),REDONDEO_ART_SAP), 0) as Kilos, ;
				0000000000.0000 as CostoUnitario, ;
				0000000000.0000 as CostoPrecio, ;
				IdArticulo ;
			From artiscanuxb a Inner Join WkDet b On Alltrim(a.scanning) == Alltrim(b.Scanning)  ;
			Group by b.Scanning ;
			Into Cursor MoviDet ReadWrite
*!*				Select TIPOCOMPFACTURAS as IdTipoComp, lnIdbOri As idb, 0 as IdFact, a.Id, ;
*!*					0000000000 as IdInt, a.scanning, uxb, Left(IdArticulo,2) As ss, ;
*!*					IIF(b.kilos > 0, ROUND(b.kilos,REDONDEO_ART_SAP), ROUND(b.cantidad,REDONDEO_ART_SAP)) as Cantidad, ;
*!*					ROUND(b.kilos,REDONDEO_ART_SAP) as Kilos, ;
*!*					0000000000.0000 as CostoUnitario, ;
*!*					0000000000.0000 as CostoPrecio, ;
*!*					IdArticulo ;
*!*				From artiscanuxb a Inner Join WkDet b On Alltrim(a.scanning) == Alltrim(b.Scanning)  ;
*!*				Group by b.Scanning ;
*!*				Into Cursor MoviDet ReadWrite
		Endif
		
		*!*	Actualizo el IdInt del Artículo
		IF This.isok
			lnIdInt = 1
			Select MoviDet
			Scan
				Replace IdInt WITH lnIdInt
				lnIdInt = lnIdInt + 1
			Endscan
			Select MoviDet
			GO top		
		Endif

		*-----------------
		*-	VALORIZACION
		*-----------------
		*-- Devuelve el COSTOPRECIO SIN IMPUESTOS, EL PRECIOVENTA SIN IMPUESTOS, IMPUESTOS INTERNOS E IVA EXENTO.
		If This.IsOk
			CREATE CURSOR CurID (ID I)
			SELECT MoviDet
			SCAN
				INSERT INTO CurID (Id) VALUES (MoviDet.Id)
			ENDSCAN
			
			loRes = Createobject( "cRes" )
			loRes.SetReqFormats( "TS.ATT" )
			loRes.AddCursor( "CurID" )
			lcXmlIds = loRes.Save()
			lcTagIds = "CurID"
			loRes.Reset()
			loRes = Null

			lcXmlCostos = This.InvocarOtraAPP( , "COT", "COTCOSTO", "ListarCostosSapxXML", lnIdEmpresaOri, lnIdRegionOri, lcXmlIds, lcTagIds)
			IF This.IsOk
				*-- Armo un cursor con los resultados
				lcEstructura = "Id I, CostoPrecio N(18,4), PrecioBase N(18,4), ImpuestoInterno N(18,4), IvaCompra N(18,4)"
				loRes = CREATEOBJECT("cres")
				loRes.ReqFormats = "DS.ADO"
				loRes.DefaultTableType = "C"
				loRes.SetTableDef (0, , ,'Costos', lcEstructura)
				LoRes.Load(lcXmlCostos)

				*!*	Actualizo Costo Unitario y Costo Precio con los datos obtenidos de la Valorización
				SELECT MoviDet
				SCAN
					SELECT * From Costos WHERE Costos.Id = MoviDet.Id INTO CURSOR auxCostos
					IF _Tally # 0
						SELECT MoviDet
						Replace CostoUnitario WITH ROUND(auxCostos.CostoPrecio,REDONDEO_TOTAL), ;
								CostoPrecio WITH ROUND(auxCostos.CostoPrecio + auxCostos.IvaCompra + auxCostos.ImpuestoInterno,REDONDEO_TOTAL)
					Endif
				ENDSCAN

				IF USED("auxCostos")
					USE IN auxCostos
				ENDIF

				*!*	Calculo la cantidad total de artículos para tenerla en cuenta por si tengo que particionar los datos
				SELECT MoviDet
				CALCULATE CNT() TO lnCantidadArti
				GO TOP
				
				*!*	Lleno ComproTerArti
				Select ComproTerArti
				Append From Dbf('MoviDet')
	
			Endif
		EndIf

		If This.IsOk
			*!*	Lleno ComproTerMotivo
			Select ComproTerMotivo
			If Reccount() = 0
				Append Blank
			Endif
			Replace IdTipoComp WITH TIPOCOMPFACTURAS, ;
				Idb With lnIdbOri, ;
				IdFact With 0, ;
				IdMotivo With 0, ;
				IdCuenta With 0, ;
				IdSubCuenta With 0, ;
				Ts With ''
		EndIf

		IF This.Isok
			*!*	Lleno ComproTerArtiFijo con el cursor valorizado y actualizo el resto de los campos
			Select ComproTerArtiFijo
			Append From Dbf('MoviDet')

			Select ComproTerArtiFijo
			Scan
				Select * From Costos WHERE Costos.Id = ComproTerArtiFijo.Id INTO CURSOR auxCostos
				IF _Tally # 0
					lnCostoPrecio = auxCostos.CostoPrecio
					lnIvaCompra  = auxCostos.IvaCompra
					lnImpuestoInterno = auxCostos.ImpuestoInterno
					SELECT ComproTerArtiFijo
					Replace ss WITH 0, ;
							TotalImpBase With Round(lnCostoPrecio * cantidad, REDONDEO_TOTAL), ;
							CPrecioImpBase With Round(lnCostoPrecio + lnIvaCompra + lnImpuestoInterno, REDONDEO_TOTAL), ;
							IvaExentoImpbase With Round(lnIvaCompra, REDONDEO_TOTAL), ;
							ImpIntImpbase With Round(lnImpuestoInterno, REDONDEO_TOTAL), ;
							TotalImp With Round(lnCostoPrecio * cantidad, REDONDEO_TOTAL), ;
							CPrecioImp With  Round(lnCostoPrecio + lnIvaCompra + lnImpuestoInterno, REDONDEO_TOTAL),;
							IvaExentoImp With Round(lnIvaCompra, REDONDEO_TOTAL), ;
							ImpIntImp With Round(lnImpuestoInterno, REDONDEO_TOTAL)
				Endif
			Endscan
		Endif

		IF USED("auxCostos")
			USE IN auxCostos
		Endif

		*-- Valido que el detalle haya quedado con artículos
		If This.IsOk
			If Reccount('ComproTerArti') = 0 OR Reccount('ComproTerArtiFijo') = 0
				This.Err.SetNew(2,lcMsgCab + ' El Telegrama no tiene detalle de artículos ')
			EndIf
		EndIf

		*!*	Preparo el XML con los datos a insertar
		If This.IsOk
			This.Res.Reset()
			This.Res.ReqFormats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			This.Res.Addcursor("ComprobaTer")
			This.Res.Addcursor("ComproTerTotalFijo")
			This.Res.Addcursor("ComproTerTotalVar")
			This.Res.Addcursor("ComproTerArti")
			This.Res.Addcursor("ComproTerArtiFijo")
			This.Res.Addcursor("ComproTerTotalSS")
			This.Res.Addcursor("ComproTerDoc")
			This.Res.Addcursor("ComproTerMotivo")
			This.Res.Addcursor("Comprotertotalcont")
			lcXml = This.Res.Save()
		Endif

		*!*	Obtengo el Número de Sucursal
		If This.IsOk
			lcXmlSucursal = This.InvocarOtraAPP( , "MNC", "Cliente", "ListarSucursales", lnIdCliente)
		Endif
		
		If This.IsOk
			*-- Armo un cursor con los resultados
			lcEstructura = "IdSucursal I, CodigoSucursal I"
			loRes = CREATEOBJECT("cres")
			loRes.ReqFormats = "DS.ADO"
			loRes.DefaultTableType = "C"
			loRes.SetTableDef (0, , ,'Sucursales', lcEstructura)
			LoRes.Load(lcXmlSucursal)
			LoRes = NULL
		Endif

		If This.IsOk
			If Reccount("Sucursales") > 0
				SELECT Sucursales
				LOCATE FOR IdSucursal = lnIdSucursal
				If Found()
					lnNroSucursal = Sucursales.CodigoSucursal
				Else
					This.Err.SetNew(-10," Número de Sucursal inexistente" )
				Endif
			Else
				This.Err.SetNew(-10," No existen Sucursales para el cliente" )
			EndIf
		Endif

		*!*	Obtengo la cantidad máxima de registros que debe tener el telegrama
		If This.IsOk
			With This.CrearNuevaEnt("ParametrosImp")
				lnCantidadMaxima = Val(.ObtenerParam(10))
				If NOT .IsOk
					This.Err.Setfrom( .err, .err.value )
				EndIf
			EndWith
		EndIf

		*!*	Si la cantidad de artículos del telegrama supera a la cantidad máxima permitida llamo a la función que particiona los datos
		IF This.Isok
			This.Res.Reset()
			Close Databases
			IF lnCantidadArti > lnCantidadMaxima
				lcRet = This.i_insertarTelegrama(lcXml, lcIdPais, ESTADO_TELEGRAMA, lnNroCliente, lnNroSucursal, 'N', lnCantidadMaxima)
			ELSE
				lcRet = This.i_insertar(lcXml, lcIdPais, ESTADO_TELEGRAMA, lnNroCliente, lnNroSucursal, 'N')
			ENDIF
		Endif

*!*			*!*	Llamo al i_insertar para grabar la Sugerencia
*!*			IF This.Isok
*!*				This.Res.Reset()
*!*				Close Databases
*!*				lcRet = This.i_insertar(lcXml, lcIdPais, ESTADO_TELEGRAMA, lnNroCliente, lnNroSucursal, 'N')
*!*			Endif

		STORE .NULL. to loRes,loResCC,loResAux,loRsFechaContable
		RELEASE loRes,loResCC,loResAux,loRsFechaContable

		*!*	Genero un mensaje para que se vea en el monitor de SGC
		If This.Isok
			This.Err.SetNew(1,lcMsgCab + "Procesado en forma correcta.")
		Endif

		Return Iif(This.IsOk,lcRet,'')

EndFunc

*===================================================================
Function i_GrabarOC(lcXmlOC, Interfaz, Tracking_ID)
*===================================================================
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Alejandro Valente 20/03/2007
	* Recibe un XML con el Nro. de Remito y el Nro. de OC para grabar el Nro. de OC en la Sugerencia.
	* Modificado 19/06/2007 Se agrega el código de artículo SGC (IdArticulo + Referencia) al Xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local loSubEnt, lcRet, loRS As ADODB.RecordSet, lcXml, loresaux, lnIdTipoComp, lnIdb, lnIdFact, lcEstructura, loRes
	LOCAL LCXMLSUG, llModificoRemito, LoResAux, lcArticulo, lcReferencia, lnId, lnPrefRem, lnNroRem, lcOc, lcParticionRemito

	lcRet = ""
	lcArticulo = ""
	lcReferencia = ""
	lnId = 0
	lcParticionRemito = ''

	If This.IsOk
		*-- Creo un res nuevo para cargar la Interfaz
		*-- Llamo al Método de la clase con el Xml que me genera 
		*-- los cursores
		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If not This.Res.LoadAny(lcXmlOC)
			This.Err.SetFrom( This.Res.Err)
		EndIf
	Endif

	*-- Genero el cursor con la OC y el remito contenidos en el XML
	IF This.IsOk
		If not This.Res.NodeToCursor("//detalle", "CabOC",;
			"Schemas\faccomprobaterarti_oc.xsd") 
				This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		EndIf
	Endif

	LoResAux = This.Global.GetResource()
	*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
	loresaux.DefaultTableType = 'C'
	loresaux.ReqFormats = 'TS.ATT'
	loResAux.SetTableDef('ArtiAtributos',,,'ArtiAtributos','Id I, IdArticulo C(8), Referencia C(3)')
	Create Cursor ArtiAtributos (Id I, IdArticulo C(8), Referencia C(3))

	*!*	Si el XML tiene datos armo un cursor con el Prefijo, Nro. de Remito y Nro. de OC
	*!*	Modificado 14/06/07 Busco el Id correspondiente al artículo que viene en el xml para obtener la partición del remito
	If This.isok
		IF USED("CabOC")
			Create Cursor RemOc(prefrem int, nrorem int, oc c(10), Id Int, particion int)
			SELECT CabOC
			CALCULATE COUNT() TO nCantReg
			IF nCantReg > 0
				SCAN
					lcArticulo = LEFT(CabOc.idarticulo,8)
					lcReferencia = SUBSTR(CabOc.idarticulo,9,3)
					If This.IsOk
						This.InvocarOtraApp(loResAux, 'MNA', 'Articom', 'ListarxCodigo', lcArticulo, lcReferencia)
					EndIf
					IF This.Isok
						lnId = ArtiAtributos.id
						lnPrefRem = VAL(LEFT(CabOC.Remito,4))
						lnNroRem = VAL(SUBSTR(CabOC.Remito,5,8))
						lcOc = PADL(CabOC.OC,10,"0")
						lcParticionRemito = This.TraerParticionRemito(lnPrefRem, lnNroRem, lnId)
					Endif

					If This.IsOk
						SELECT RemOc
						APPEND BLANK
						Replace prefrem WITH lnPrefRem, ;
							nrorem WITH lnNroRem, ;
							oc WITH lcOc, ;
							id WITH lnId, ;
							particion WITH VAL(lcParticionRemito)
					Endif
				ENDSCAN
			ELSE
				lcRet = this.err.setnew (3, "No hay datos de OC para procesar.")
			ENDIF
		ENDIF
	Endif

*!*		If This.isok
*!*			IF USED("CabOC")
*!*				Create Cursor RemOc(prefrem int, nrorem int, oc c(10))
*!*				SELECT CabOC
*!*				CALCULATE COUNT() TO nCantReg
*!*				IF nCantReg > 0
*!*					SCAN
*!*						SELECT RemOc
*!*						APPEND BLANK
*!*						Replace prefrem WITH VAL(LEFT(CabOC.Remito,4)), ;
*!*								nrorem WITH VAL(SUBSTR(CabOC.Remito,5,8)), ;
*!*								oc WITH PADL(CabOC.OC,10,"0")
*!*					ENDSCAN
*!*				ELSE
*!*					lcRet = this.err.setnew (3, "No hay datos de OC para procesar.")
*!*				ENDIF
*!*			ENDIF
*!*		Endif

	*!*	Con el cursor armo el XML necesario para traer la secuencia del Remito
	IF This.Isok
		loresaux = This.Global.GetResource()
		*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
		loresaux.DefaultTableType = 'C'
		loresaux.ReqFormats = 'TS.ATT'
		loresaux.AddCursor('RemOc')
		lcXML = loresaux.Save('RemOc')
	Endif

	*!*	Traigo la secuencia del remito
	If This.IsOk
		This.res.reset()
		lcXmlSug = This.ListaRemito(lcXml, "RemOc")
	Endif

	If This.isok
		*-- Armo un cursor con los resultados
		lcEstructura = "IdTipocomp I, Idb I, Idfact I"
		loRes = CREATEOBJECT("cres")
		loRes.ReqFormats = "DS.ADO"
		loRes.DefaultTableType = "C"
		loRes.SetTableDef (0, , ,'Remitos', lcEstructura)
		LoRes.Load(lcXmlSug)
		LoRes = NULL
	Endif

	*!*	Valido que exista la secuencia del Remito
	If This.IsOk
		lnIdTipoComp = 0
		lnIdb = 0
		lnIdFact = 0
		Select Remitos
		CALCULATE count() TO nCount
		IF nCount = 0
			lcRet = this.err.setnew (3, "No se encontró la secuencia del remito.")
		Else
			Select Remitos
			*!*	Uso llModificoRemito para indicarle al t_grabar que modifique los remitos solo una vez dentro del scan, 
			*!*	ya que en el xml tengo todos los remitos y sino estaría modificando lo mismo por cada registro que recorro
			llModificoRemito = .T.
			Scan
				lnIdTipoComp = Remitos.IdTipoComp
				lnIdb = Remitos.Idb
				lnIdFact = Remitos.IdFact
				*-- invoca al componente transaccional y retorna
				If This.IsOk
					lcRet = This.InvocarT("t_GrabarOC",lcXml, lnIdTipoComp, lnIdb, lnIdFact, llModificoRemito)
				Endif				
				llModificoRemito = .F.
			Endscan
*!*				Select Remitos
*!*				Go top
*!*				lnIdTipoComp = Remitos.IdTipoComp
*!*				lnIdb = Remitos.Idb
*!*				lnIdFact = Remitos.IdFact
		Endif
	Endif

*!*		*-- invoca al componente transaccional y retorna
*!*		If This.IsOk
*!*			lcRet = This.InvocarT("t_GrabarOC",lcXml, lnIdTipoComp, lnIdb, lnIdFact)
*!*		Endif

	Return Iif(This.IsOk, lcRet, NULL)

Endfunc

*===================================================================
Function t_GrabarOC(LcXML, tnIdTipoComp, tnIdb, tnIdFact, tlModificoRemito)
*===================================================================
	LOCAL lcret

	lcret = ""

	*-- Llamo a la Función que modifica el remito agregándole el Nro. de OC
	IF This.IsOk
		If tlModificoRemito
			lcret = This.ModificarRemitos(LcXML, "RemOc")
		Endif
	EndIf

	*-- Cambio el estado de las solicitudes a "G" Generadas
	IF This.IsOk
		IF NOT This.ProcEjecutar("CambiarEstadoXml", '', '', ESTADO_GENERADA, tnIdTipoComp, tnIdb, tnIdFact)
			This.Err.setnew( 123, 'No se pudo actualizar el estado de las solicitudes.')
		ENDIF
	ENDIF
		
	*-- Cambio el estado de las solicitudes en la cabecera de Envíos a "P" para SAP Disco las Facture
	If This.IsOk
		With This.CrearNuevaEnt("SAPCompEnvioCAB")
			.CambiarEstadoEnvio(tnIdTipoComp, tnIdb, tnIdFact, ESTADO_PENDIENTE_ENVIO)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endwith
	Endif

	RETURN IIF(this.IsOk, lcret, null)

ENDFUNC

*===================================================================
Function t_ModificarFacturaExportacion(LcXML, tnIdTipoComp, tnIdb, tnIdFact)
*===================================================================
	Local lcRet
	
	lcRet = Null
	
	*-- prepara datos y subentidades
	If This.XmlToRes( lcXml)
		This.PrepararSubEnt()
	EndIf 
	*-- revalida
	If This.IsOk 
		This.Revalidar( beTipoValModi)
	EndIf 
	*-- realiza la accion
	If This.IsOk 
		If This.UsaManliba
			lcRet = This.ModificarReal()
			If This.IsOk
				This.PostModificarReal()
			EndIf
		Else
			lcRet = This.Modificar()
		EndIf
	EndIf 
	
	IF This.IsOK 
		IF !This.ProcEjecutar("ModificarAsientos", tnIdTipoComp, tnIdb, tnIdFact)
			This.Err.Setfrom( This.err, This.err.value )
		ENDIF 
	ENDIF 
	
	Return lcRet

ENDFUNC

*===================================================================
*===================================================================
Function ListaRemito(lcXMLRem, lcTagXMLRem)
*===================================================================
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Diego Piña (19/03/2007): Lista remitos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lcXml

	This.Res.reqFormats = 'TS.ATT'
	IF !this.ProcListar("ListarRemitos", lcXMLRem, lcTagXMLRem)
		This.Err.SetFrom( This.Err, This.Err.Value)
	ELSE
		lcXml = This.Res.Save()
	ENdif
	
	Return Iif(This.IsOk, lcXml, '')
Endfunc
*===================================================================

*===================================================================
Function ModificarRemitos(lcXMLRem, lcTagXMLRem)
*===================================================================
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Diego Piña (19/03/2007): Modifica remitos
	* Alejandro Valente (13/08/2007): Cambio ProcEjecutarRet por ProcEjecutar porque el sp no devuelve valor
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lcXMLRem, lcXml

	If !This.ProcEjecutar("ModificarRemitos", lcXMLRem, lcTagXMLRem)
		This.Err.SetFrom( This.Err, This.Err.Value)
	Else
		lcXml = This.Res.Save()
	EndIf

	Return Iif(This.IsOk, lcXml, '')

*!*		IF This.IsOk
*!*			Return This.ProcEjecutarRet("ModificarRemitos", lcXMLRem, lcTagXMLRem)
*!*		EndIf

Endfunc
*=============================

*================================================================================
	Function i_insertarTelegrama(tcXml, tcPais ,tcTipo, tcNroCliente, tcNroSucursal, tcTransf, tnCantidadMaxima)
*--------------------------------------------------------------------------------
	* Alejandro Valente: 05/06/2007 - Para llamar al t_insertarTelegrama
*================================================================================
	LOCAL lcResult
	Local loRS As ADODB.RecordSet

	If This.XmlToRes(tcXml)
		loRS = This.Res.GetRS(This.NomTabla)
	Endif

	*!*	Armo el XML con los Remitos a Insertar
	If This.IsOk
		Create Cursor auxRem(prefrem int, nrorem int, particion int, cantparticion int, idtipocomp int, idb int , idfact int)
		Select auxRem
		With loRS
			If .RecordCount > 0
				.MoveFirst
				Do While Not loRS.Eof
					Append Blank
					Replace prefrem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,8,4)), ;
							nrorem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,12,8)), ;
							particion WITH 0, ;
							cantparticion WITH 0, ;
							idtipocomp WITH loRS.Fields("Idtipocomp").Value, ;
							idb WITH loRS.Fields("idb").Value, ;
							idfact WITH loRS.Fields("idfact").Value
					.MoveNext
				Enddo
			Endif
		EndWith
	Endif

	IF This.Isok
		loresaux = This.Global.GetResource()
		*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
		loresaux.DefaultTableType = 'C'
		loresaux.ReqFormats = 'TS.ATT'
		loresaux.AddCursor('auxRem')
		lcXMLRemito = loresaux.Save('auxRem')
	Endif


	*-- invoca al componente transaccional y retorna
	If This.IsOk
		lcResult = This.InvocarT("t_InsertarTelegrama", tcXml, tcPais ,tcTipo, tcNroCliente, tcNroSucursal, tcTransf, lcXMLRemito, tnCantidadMaxima)
	Endif

	Return Iif(This.IsOk, lcResult , Null)

*===================================================================
Function t_InsertarTelegrama(lcXml, lcPais ,lcTipo, lcNroCliente, lcNroSucursal, lcTransf, lcXMLRemito, lnCantidadMaxima)
*===================================================================
* Inserta la entidad cuyos datos (no updategram) se especifican
* (uno o más registros)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		LOCAL LoResAux
		Local lorsComproTerArtiaux As ADODB.RecordSet
		LOCAL lnCant, lnCantParticion, lnDesde, lcXmlAux

		This.IdTipoComp = 5
		lcRet = Null
		
		lnCant = 0
		lnCantParticion = 1
		lnDesde = 0

		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			This.revalidar(betipovalinse)
		Endif

		If This.IsOk
			LoResAux = This.Global.GetResource()
			LoResAux.ReqFormats = 'DS.ADO'
			LoResAux.DefaultTableType = "R"		&& Recordset
			LoResAux.Load(lcXml)
		Endif

		*!*	Verifico si tengo que particionar el archivo
		If This.IsOk
			If LoResAux.IsTable("ComproTerArti")
				lorsComproTerArtiaux = LoResAux.getRs("ComproTerArti")
				If lorsComproTerArtiaux.RecordCount > lnCantidadMaxima &&(Parametro con la particion)
					lnCantParticion = CEILING(lorsComproTerArtiaux.RecordCount / lnCantidadMaxima)
				Endif
			Endif
		Endif

		LoResAux = NULL

		*!*	Armo el cursor de Remitos porque si tengo que particionar actualizo los campos particion y cantparticion
		If This.IsOk
			LoResAux = This.Global.GetResource()
			With LoResAux
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.SetTableDef(0, , , "auxRem", ;
				 "prefrem int, nrorem int, particion int, cantparticion int, idtipocomp int, idb int , idfact int")
				.Load(lcXMLRemito)
				.Reset()
			EndWith
		Endif

		If This.Isok
			lcXmlAux = lcXml
			*!*	Preparo los recordset para armar el xml particionado
			FOR I = 1 TO lnCantParticion
				If lnCantParticion > 1
*!*						If I > 1
*!*							If This.IsOk And !Empty(This.CampoIdInterno)
*!*								This.ObtieneyReemplazaIdInterno()
*!*							Endif
*!*						Endif

					IF This.Isok
						THIS.ParticionarRs(lcXmlAux, "ComproTerArti", lnCantidadMaxima, lnDesde, .t.)
					Endif

					IF This.Isok
						THIS.ParticionarRs(lcXmlAux, "ComproTerArtiFijo", lnCantidadMaxima, lnDesde, .t.)
					Endif

					*!*	Actualizo en el remito los campos que indican el nro. de partición y la cantidad total de particiones
					IF This.Isok
						If USED("auxRem")
							SELECT auxRem
							Replace particion WITH I, cantparticion WITH lnCantParticion
							loresaux.AddCursor('auxRem')
							lcXMLRemito = loresaux.Save('auxRem')
						Endif
					Endif

					lnDesde = lnDesde + lnCantidadMaxima
				Endif

				*!*	Llamo al i_insertar para grabar la Sugerencia
				IF This.Isok
					lcXml = this.res.save()
					lcRet = This.InvocarOtraAPP("DS.ADO", "FAC", "FACComprobaterArti", "Insertar", lcXml, lcPais ,lcTipo, lcNroCliente, lcNroSucursal, lcTransf, lcXMLRemito)
				Endif
			Endfor
		Endif

		This.Res.Reset()
		Close Databases

		STORE .NULL. to loResAux
		RELEASE loResAux

		Return Iif(This.IsOk,lcRet,'')

	Endfunc

	*===============================================================================================================
	Function ParticionarRs(tcXml, tcRs, tnCantParticion, tnDesde, tlActualizarIdInt)
	* Particiona un recordset en N registros
	* tcXml: Xml con el recordset
	* tcRs: Recordset a particionar
	* tnCantParticion: Cantidad de registros con los que debe quedar el recordset
	* tnDesde: Indica desde que registro comienzo a particionar
	*===============================================================================================================
		Local loRSOrig As ADODB.RecordSet
		Local loRSaux As ADODB.RecordSet
		Local loResAux, lnCant, icount, lnIdInt

		lnCant = 0
		lnIdInt = 0
		
		If This.IsOk
			loResAux = This.Global.GetResource()
			loResAux.ReqFormats = 'DS.ADO'
			loResAux.DefaultTableType = "R"		&& Recordset
			loResAux.Load(tcXml)
		Endif

		If This.IsOk
			If loResAux.IsTable(tcRs)
				loRSaux = loResAux.getRs(tcRs)
				loRSOrig = This.Res.GetRS(tcRs)
				*!*	Borro los registros del original
				IF loRSOrig.RecordCount > 0
					Do While (Not loRSOrig.Eof)
						loRSOrig.Delete 
						loRSOrig.MoveNext
					Enddo
				Endif
				If loRSaux.RecordCount > 0
					loRSaux.MoveFirst
					*!*	Pasa los datos de la auxiliar al RecordSet original hasta completar la cantidad
					Do While lnCant < tnCantParticion + tnDesde
						IF loRSaux.Eof
							Exit
						Endif
						IF loRSaux.Bookmark > tnDesde
							loRSOrig.AddNew()
							lnIdInt = lnIdInt + 1
							For icount = 0 To (loRSaux.Fields.Count - 1)
								If Not Isnull(loRSaux.Fields(icount).Value)
									loRSOrig.Fields(icount).Value = loRSaux.Fields(icount).Value
								Endif
							Next
							If tlActualizarIdInt
								loRSOrig.Fields("IdInt").Value = lnIdInt
							ENDIF
							loRSOrig.UpdateBatch
						Endif
						lnCant = lnCant + 1
						loRSaux.MoveNext
					Enddo
				Endif
			Endif
		Endif

		Return Iif(This.IsOk, '', Null)
	EndFunc

	*===================================================================
	Function TraerParticionRemito(tnPrefRem, tnNroRem, tnId)
	*===================================================================
		* Trae la partición del remito
		If This.IsOk
			lcRet = This.ProcEjecutarRet( "TraerParticionRemito", tnPrefRem, tnNroRem, tnId)
		EndIf
			
		Return Iif(This.IsOk, lcRet, Null)
*=====================================================================================
	FUNCTION i_InsertarFactExportacion(lcXml,lcPais ,lcTipo, LcNroCliente, lcNroSucursal, lcTransf)
	*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
	

	Local loRS As ADODB.RecordSet, loRsArt As ADODB.RecordSet
		Local loRsFijo As ADODB.RecordSet, loRsVar As ADODB.RecordSet
		Local loRsTotalFijo As ADODB.RecordSet, loRsTotalVar As ADODB.RecordSet
		Local loRsSS As ADODB.RecordSet
		Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo
		Local lcResult, lcRet
		Local lcXml, lcXmlStock, lcXmlAsiento, lcXmlArticulos, lcXmlFactCab 
		Local lnIdb, lnIdTipo, llGeneraMoviStock ,loRsMot
		Local lnporcIVA, lnSSant, lnSumaSs, lnSumaSSB, lnSumaTotal, lnSumaTotalB, lnIva, lnIvaB
		Local lcXmlSAP, lcPD, lnCC, lcFecha, LCXMLCC, LCXMLREMITO
		LOCAL loresaux
		Local LORSCONT, LORESCC
		Local lcEstructura

		*-- Defino el código de país
		This.CodigoPais = lcPais

		*-- prepara datos y subentidades
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		*-- Se fuerza el nombre de la tabla de cabecera
*--		This.NomTabla = "ComprobaTer"
		*-- Preparo RecordSets
		If This.IsOk
			loRS 		= This.Res.GetRS(This.NomTabla)
			loRsArt 	= This.Res.GetRS("ComproTerArti")
			loRsFijo 	= This.Res.GetRS("ComproTerArtiFijo")
*			loRsVar 	= This.Res.GetRS("ComproTerArtiVar")

			loRsSS 		= This.Res.GetRS("ComproTerTotalSS")
			loRsTotalFijo = This.Res.GetRS("ComproTerTotalFijo")
			**loRsTotalFijo = This.Res.GetRS("ComproTerArtiFijo") &&ComproTerTotalFijo

			loRsTotalVar = This.Res.GetRS("ComproTerTotalVar")
			loRsMot      = This.Res.GetRS("ComproTerMotivo")
			loRsCont	 = This.Res.GetRs("Comprotertotalcont")
		Endif
		
		*-- Guardo un xml de los artículos antes que sufra updates para luego controlar el stock
		lcXmlArticulos = this.res.save("ComproTerArti")


		*-- Tomo algunos datos y cargo otros
		If This.IsOk And loRS.RecordCount > 0 then
			This.IdTipoComp = loRS.Fields("IdTipoComp").Value
			lnIdEmpresa		= loRS.Fields("IdEmpresa").Value
			lnIdRegion 		= loRS.Fields("IdRegion").Value
			lnIdb 			= loRS.Fields("Idb").Value

			&& Emision = S : Factura por Transferencia
			&& Emision = N : Factura cargando a mano los artículos
			loRS.Fields("Emision").Value 	= lcTransf && Este campo se levanta cuando vuelve el comprobante en la cta cte del cliente para saber si mueve stock o no.
			loRS.Fields("Estado").Value 	= ESTADO_FACTER_GENERADA && "G"
			loRS.Fields("Origen").Value 	= "A"
				** --------- Inicio Jhon ------------------
			**loRS.Fields("MontoPendiente").Value        = 0
			**loRS.Fields("MontoOriginal").Value 	       = 0
			loRS.Fields("MontoPendiente").Value        = loRsFijo.Fields("totalimp").Value
			loRS.Fields("MontoOriginal").Value 	       = loRsFijo.Fields("totalimp").Value
*!*				loRsTotalFijo.Fields("totalimpBase").Value = loRsTotalFijo.Fields("totalimp").Value
*!*			
*!*				loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = loRsTotalFijo.Fields("CBrutoImp").Value
*!*				loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = loRsTotalFijo.Fields("CPrecioImp").Value
*!*				loRsTotalFijo.Fields("CFactImpBase").Value 		 = loRsTotalFijo.Fields("CFactImp").Value
*!*				loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = loRsTotalFijo.Fields("CFactSImpImp").Value
*!*				loRsTotalFijo.Fields("CNetoImpBase").Value 		 = loRsTotalFijo.Fields("CNetoImp").Value 
*!*				loRsTotalFijo.Fields("RecImpBase").Value 		 = loRsTotalFijo.Fields("RecImp").Value 
*!*				loRsTotalFijo.Fields("RecFinImpBase").Value 	 = loRsTotalFijo.Fields("RecFinImp").Value
*!*				loRsTotalFijo.Fields("OtrosGastosImpBase").Value = loRsTotalFijo.Fields("OtrosGastosImp").Value
*!*				loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = loRsTotalFijo.Fields("DtoCajaImp").Value
*!*				loRsTotalFijo.Fields("IVAImpBase").Value 		 = loRsTotalFijo.Fields("IVAImp").Value 
*!*				loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = loRsTotalFijo.Fields("IVAExentoImp").Value
			** --------- FIN  Jhon ------------------
		Endif

		*-- Traigo el idb de la administración
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		Endif

		*-- Traigo el prefijo
		If This.IsOk
			*-- Se obtiene el prefijo del cc y no el de administración
			*--lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm)		
			lnPrefijo = This.ObtenerPrefijoInterno(lnIdb)
			*-- cargo el prefijo
			If This.IsOk
				loRS.Fields("Prefijo").Value = lnPrefijo
			Endif
		Endif

** Jhon Valer - Baufest
		*-- obtengo el IVA
			If This.IsOk
			lnporcIVA = This.ObtenerIva()
			Endif
*********************************************

	*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		Endif

		IF This.IsOk
			*-- Guardo un xml de la cabecera 
			lcXmlFactCab = this.res.save(This.NomTABLA)
			ResCab = CREATEOBJECT("cres")
			ResCab.ReqFormats = "DS.ADO"
			ResCab.DefaultTableType = "C"
			ResCab.SetTableDef (0, , ,'ComproTer',"Idb I, IdFact I, idtipocomp I, idtipocompdet I, nrofactura I , FhGeneracion D, IdCliente I, Observaciones C(254)")
			ResCab.Load(lcXmlFactCab)
			ResCab = null
		ENDIF
		
		*!*Cargo los articulos en un cursor
		IF This.IsOk
			ResArt = CREATEOBJECT("cres")
			ResArt.ReqFormats = "DS.ADO"
			ResArt.DefaultTableType = "C"
			ResArt.SetTableDef (0, , ,'ComproTerArti'," id I, Scanning C(20), UxB I, Cantidad N(15,3), Kilos N(18,3), CostoUnitario Y, CostoPrecio Y")
			ResArt.Load(lcXmlArticulos)
			ResArt = null
		ENDIF 
	
** Jhon Valer - Baufest - Valorizacion			
		If This.IsOk
				loRsArt.Sort = "SS ASC"
				lnSumaTotal  = 0
				lnSumaTotalB = 0
*!*				
				If loRsArt.RecordCount > 0
					loRsArt.MoveFirst
					Do While (Not loRsArt.Eof)
						lnSSant = loRsArt.Fields("SS").Value
						lnSumaSs  = 0
						lnSumaSSB = 0

*!*						*-- Por Sector Sección (SS)
						Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
							lnId = loRsArt.Fields("Id").Value
							loRsFijo.Filter = 'Id= ' + Transform(lnId)
							IF loRsFijo.RecordCount > 0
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
									loRsFijo.Fields("TotalImp").Value 		    = loRsArt.Fields("costoprecio").Value * loRsFijo.Fields("Cantidad").Value
								ENDIF
								IF EMPTY(loRsFijo.Fields("TotalImpBase").Value)
									loRsFijo.Fields("TotalImpBase").Value 	    = loRsArt.Fields("costoprecio").Value * loRsFijo.Fields("Cantidad").Value
								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CBrutoImpBase").Value)
*!*									loRsFijo.Fields("CBrutoImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CPrecioImpBase").Value)
*!*									loRsFijo.Fields("CPrecioImpBase").Value     = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactImpBase").Value)
*!*									loRsFijo.Fields("CFactImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactSImpImpBase").Value)
*!*									loRsFijo.Fields("CFactSImpImpBase").Value   = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CNetoImpBase").Value)
*!*									loRsFijo.Fields("CNetoImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecImpBase").Value)
*!*									loRsFijo.Fields("RecImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecFinImpBase").Value)
*!*									loRsFijo.Fields("RecFinImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("OtrosGastosImpBase").Value)
*!*									loRsFijo.Fields("OtrosGastosImpBase").Value = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("DtoCajaImpBase").Value)
*!*									loRsFijo.Fields("DtoCajaImpBase").Value 	= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAImpBase").Value)
*!*									loRsFijo.Fields("IVAImpBase").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAExentoImpBase").Value)
*!*									loRsFijo.Fields("IVAExentoImpBase").Value   = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("ImpIntImpBase").Value)
*!*									loRsFijo.Fields("ImpIntImpBase").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CBrutoImp").Value)
*!*									loRsFijo.Fields("CBrutoImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CPrecioImp").Value)
*!*									loRsFijo.Fields("CPrecioImp").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactImp").Value)
*!*									loRsFijo.Fields("CFactImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CFactSImpImp").Value)
*!*									loRsFijo.Fields("CFactSImpImp").Value 	    = 0.01 
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("CNetoImp").Value)
*!*									loRsFijo.Fields("CNetoImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecImp").Value)
*!*									loRsFijo.Fields("RecImp").Value 			= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("RecFinImp").Value)
*!*									loRsFijo.Fields("RecFinImp").Value 		    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("OtrosGastosImp").Value)
*!*									loRsFijo.Fields("OtrosGastosImp").Value 	= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("DtoCajaImp").Value)
*!*									loRsFijo.Fields("DtoCajaImp").Value 		= 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAImp").Value)
*!*									loRsFijo.Fields("IVAImp").Value 			= 0.01 
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("IVAExentoImp").Value)
*!*									loRsFijo.Fields("IVAExentoImp").Value 	    = 0.01
*!*								ENDIF
*!*								IF EMPTY(loRsFijo.Fields("ImpIntImp").Value)
*!*									loRsFijo.Fields("ImpIntImp").Value 		    = 0.01
*!*								ENDIF
*!*								
*!*								*-- Para que no sume varias veces el 0.01
								IF NOT EMPTY(lnSumaSs) AND loRsFijo.Fields("TotalImp").Value = 0.01
									lnSumaSs = lnSumaSs
								ELSE
									*lnSumaSs = lnSumaSs + (loRsFijo.Fields("TotalImp").Value * loRsFijo.Fields("Cantidad").Value)
									lnSumaSs = lnSumaSs + (loRsArt.Fields("costoprecio").Value * loRsFijo.Fields("Cantidad").Value)
								ENDIF
*!*								
*!*								*-- Para que no sume varias veces el 0.01
								IF NOT Empty(lnSumaSSB) AND loRsFijo.Fields("TotalImpBase").Value = 0.01
									lnSumaSSB = lnSumaSSB
								ELSE
									**lnSumaSSB = lnSumaSSB + (loRsFijo.Fields("TotalImpBase").Value * loRsFijo.Fields("Cantidad").Value)
									lnSumaSSB = lnSumaSSB + (loRsArt.Fields("costoprecio").Value * loRsFijo.Fields("Cantidad").Value)
								ENDIF		
							ENDIF
*!*							
							loRsFijo.Filter = ''
							loRsArt.MoveNext

						ENDDO

*!*						*-- Totales por sector sección
						If Not Empty(lnSumaSSB)
							loRsSS.AddNew
							loRsSS.Fields("SS").Value 				= lnSSant
							loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL)
							loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL)
						Endif
*!*						
*!*						*-- Totales
						lnSumaTotal  = lnSumaTotal  + lnSumaSs
						lnSumaTotalB = lnSumaTotalB + lnSumaSSB

					Enddo
				Endif
			If This.IsOk
				*-- Redondeos
				lnSumaTotal		= Round(lnSumaTotal,  REDONDEO_TOTAL )
				lnSumaTotalB	= Round(lnSumaTotalB, REDONDEO_TOTAL )
				**lnIva			= Round(lnSumaTotal  * lnporcIVA / 100, REDONDEO_TOTAL )
				**lnIvaB			= Round(lnSumaTotalB * lnporcIVA / 100, REDONDEO_TOTAL )
				
				loRsTotalFijo.AddNew
				*--RecordSets de Totales
				loRsTotalFijo.Fields("TotalImpBase").Value 		 = lnSumaTotalB
				loRsTotalFijo.Fields("CBrutoImpBase").Value 	 = 0.00
				loRsTotalFijo.Fields("CPrecioImpBase").Value 	 = 0.00
				loRsTotalFijo.Fields("CFactImpBase").Value 		 = 0.00
				loRsTotalFijo.Fields("CFactSImpImpBase").Value 	 = lnSumaTotalB
				loRsTotalFijo.Fields("CNetoImpBase").Value 		 = 0.00
				loRsTotalFijo.Fields("RecImpBase").Value 		 = 0.00
				loRsTotalFijo.Fields("RecFinImpBase").Value 	 = 0.00
				loRsTotalFijo.Fields("OtrosGastosImpBase").Value = 0.00
				loRsTotalFijo.Fields("DtoCajaImpBase").Value 	 = 0.00
				loRsTotalFijo.Fields("IVAImpBase").Value 		 = 0.00
				loRsTotalFijo.Fields("IVAExentoImpBase").Value 	 = 0.00
				loRsTotalFijo.Fields("TotalImp").Value 			 = lnSumaTotal
				loRsTotalFijo.Fields("CBrutoImp").Value 		 = 0.00
				loRsTotalFijo.Fields("CPrecioImp").Value 		 = 0.00
				loRsTotalFijo.Fields("CFactImp").Value 			 = 0.00
				loRsTotalFijo.Fields("CFactSImpImp").Value 		 = lnSumaTotal
				loRsTotalFijo.Fields("CNetoImp").Value 			 = 0.00
				loRsTotalFijo.Fields("RecImp").Value 			 = 0.00
				loRsTotalFijo.Fields("RecFinImp").Value 		 = 0.00
				loRsTotalFijo.Fields("OtrosGastosImp").Value 	 = 0.00
				loRsTotalFijo.Fields("DtoCajaImp").Value 		 = 0.00
				loRsTotalFijo.Fields("IVAImp").Value 			 = 0.00
				loRsTotalFijo.Fields("IVAExentoImp").Value 		 = 0.00
			Endif

Set Step On

	loRS.Fields("MontoPendiente").Value        = lnSumaTotal
	loRS.Fields("MontoOriginal").Value 	       = lnSumaTotal

*---* DIEGO PIÑA - 20060110: Lo comenté porque los conceptos variables de la factura no tienen que ser insertados en los
*---*                        conceptos variables de los artículos.
*!*				If This.IsOk And loRsArt.RecordCount > 0
*!*					loRsTotalVar.Filter = "IdConcepto < " + Alltrim(Str(CONCEPTO_MAXIMO_IMPUESTOS)) + " or IdConcepto >= " + Alltrim(Str(CONCEPTO_MINIMO_IMPUESTOS))
*!*					loRsTotalVar.Sort = "IdConcepto ASC"
*!*					
*!*					If loRsTotalVar.RecordCount > 0
*!*						loRsTotalVar.MoveFirst
*!*						
*!*						Do While Not loRsTotalVar.Eof
*!*							loRsArt.MoveFirst
*!*							
*!*							Do While Not loRsArt.Eof
*!*								loRsVar.AddNew
*!*								loRsVar.Fields("Id").Value 				   = loRsArt.Fields("Id").Value
*!*								loRsVar.Fields("Scanning").Value 		   = loRsArt.Fields("Scanning").Value
*!*								loRsVar.Fields("UxB").Value 			   = loRsArt.Fields("UxB").Value
*!*								loRsVar.Fields("IdConcepto").Value 		   = loRsTotalVar.Fields("IdConcepto").Value
*!*								loRsVar.Fields("Importe").Value 		   = loRsTotalVar.Fields("Importe").Value
*!*								loRsVar.Fields("ImporteBase").Value 	   = loRsTotalVar.Fields("Importe").Value

*!*								loRsArt.MoveNext
*!*							Enddo

*!*							loRsTotalVar.MoveNext
*!*						Enddo
*!*					Endif
*!*					loRsTotalVar.Filter = ""
*!*				Endif

			IF This.IsOk
				loResCC = CREATEOBJECT("CRES")
				loResCC.ReqFormats = 'DS.ADO'
				loResCC.DefaultTableType = 'C'
				LoResCC.SetTableDef (0, , ,"CC", "idb I, cc I, PD c(1)")
				lcXmlCC = This.InvocarOtraAPP( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)	
				loResCC = NULL
			ENDIF
			
			IF This.IsOk
				SELECT CC
				Count For Not Deleted() To lnTotalCC
				IF lnTotalCC > 0
					SELECT CC
					LOCATE FOR idb = lnidb
					IF FOUND()
						lnCC = CC.CC
						lcPD = CC.PD
					ENDIF
				ENdif
			ENDIF

			
			*-- Si no es transferencia mueve stock.			
			IF lcTransf = 'N'
				llGeneraMoviStock = .T.
*!*					If This.IsOk
*!*						lnIdTipo = This.ObtenerTipoCC(lnIdb)
*!*						If This.IsOk And (lnIdTipo = 'C' Or lnIdTipo = 'D')
*!*							llGeneraMoviStock = .F.
*!*						Else
*!*							llGeneraMoviStock = .T.
*!*						ENDIF
*!*	*!*					IF llGeneraMoviStock = .T.
*!*	*!*						IF lcPD = 'S'
*!*	*!*							llGeneraMoviStock = .F.
*!*	*!*						ENDIF
*!*	*!*					ENDIF
*!*					ENDIF

				*-- Genero el Xml del Stock si corresponde
				If This.IsOk And llGeneraMoviStock
					IF loRS.Fields("IdTipoComp").Value <> 7
						*Alejandro Valente: 06/06/07 Para telegramas no se controla Stock
						If lcTipo = ESTADO_TELEGRAMA
							lcXmlStock = This.PrepararMoviStock(lcPD)
						Else
							If this.ControlStock(lcXmlArticulos, lnIdb, lcPD)
								lcXmlStock = This.PrepararMoviStock(lcPD)
							Endif
						Endif
*!*							*Daniel Lacunza: Acá se valida el control de Stock (29/09/2006)
*!*							IF this.ControlStock(lcXmlArticulos, lnIdb, lcPD)
*!*								lcXmlStock = This.PrepararMoviStock(lcPD)
*!*							ENDIF
						
					*-- DIEGO PIÑA: Se comenta por definición pasado por Bernad.
					*-- El movimiento de stock se hace directamente cuando vuelve el comprobane legal.
*!*					ELSE
*!*						lcXmlStock = This.PrepararMoviStock(lcPD)
					ENDIF
				ENDIF
			ENDIF
		ENDIF

		*--------------------
		*--    ASIENTO
		*--------------------
			Local lnTotalFacturado ,  lnIVAExento , lnCP , lnIva ,lnIdEmpOrigen ,lnIdTipoCompDet, lnImpInt, lnCuenta, lnSubCuenta
			lcXmlAsiento =""
			Set Step On
			
*!*			*--Seba 10/02/2005
			If This.IsOk
*!*				set ste
*!*				If lnIdEmpresa = 1
					lnIdEmpOrigen     = loRs.Fields("IdEmpresa").Value
					lnIdTipoCompDet   = loRs.Fields("idTipoCompDet").Value 
					**lnTotalFacturado  = loRsTotalFijo.Fields("totalimpbase").Value
					lnTotalFacturado  = lnSumaTotal
					lnIVAExento       = loRsTotalFijo.Fields("ivaexentoimpbase").Value
					lnCP              = loRsTotalFijo.Fields("cfactsimpimpbase").Value 
					lnIva             = loRsTotalFijo.Fields("ivaimpbase").Value
					lnImpInt          = loRsTotalFijo.Fields("impintimp").Value
					lnCuenta          = loRsMot.Fields("idCuenta").value
					lnSubCuenta       = loRsMot.Fields("idSubCuenta").value

					If This.IsOk
						lcXmlAsiento = This.GenerarXMLAsientoFacturaExportacion(lnIdEmpOrigen,lnIdbAdm ,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , "A")
					Endif					
*!*				Endif
*!*					
			Endif
*!*			*--Grabo en la Cuenta Corriente 
*!*			If This.IsOK
*!*				If lnIdEmpresa = 1
*!*					This.PrepararCtaCteCli()	
*!*				Endif
*!*			ENDIF
		
*======================================================================
*======================================================================
*======================================================================

	*-- Genero XML de estructura SAP

	lcXmlSAP = this.GenerarXMLEstructuraSAP(lcTipo, LcNroCliente, lcNroSucursal)
		
	*-- Borro la estructura de Valor Base Cont para que no inserte registros
		IF loRsCont.RecordCount > 0
			loRsCont.delete
		ENDIF	

	*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk And This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables(lcXml, "Upsert", "I")
		Endif
Set Step On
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
*!*				If lnIdEmpresa = 1
*!*					lcXml = This.Res.Save(This.NomTabla,"CtaCteCliente")
*!*				Else
*!*					lcXml = This.Res.Save(This.NomTabla,'*')				
				lcXml = This.Res.Save(This.NomTabla,'ComproTerArti')

*!*				Endif
		ENDIF
		
*!*			*!*	Alejandro Valente 20/03/2007 Para Telegramas armo el XML con el Remito a Insertar
*!*			*!*	07/06/2007 Si la cantidad de artículos del telegram no supera el máximo permitido, acá armo el xml del remito, 
*!*			*!*	sino ya viene armado de i_insertarTelegrama y lo que hago es actualizar el IdFact
*!*			IF EMPTY(lcXMLRemito)
*!*				If This.IsOk
*!*					Create Cursor auxRem(prefrem int, nrorem int, particion int, cantparticion int, idtipocomp int, idb int , idfact int)
*!*					If lcTipo = ESTADO_TELEGRAMA
*!*						Select auxRem
*!*						With loRS
*!*							If .RecordCount > 0
*!*								.MoveFirst
*!*								Append Blank
*!*								Replace prefrem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,8,4)), ;
*!*									nrorem WITH VAL(SUBSTR(loRS.Fields("observaciones").Value,12,8)), ;
*!*									particion WITH 1, ;
*!*									cantparticion WITH 1, ;
*!*									idtipocomp WITH loRS.Fields("Idtipocomp").Value, ;
*!*									idb WITH loRS.Fields("idb").Value, ;
*!*									idfact WITH loRS.Fields("idfact").Value
*!*							Endif
*!*						EndWith
*!*					Endif
*!*				Endif

*!*				IF This.Isok
*!*					loresaux = This.Global.GetResource()
*!*					*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
*!*					loresaux.DefaultTableType = 'C'
*!*					loresaux.ReqFormats = 'TS.ATT'
*!*					loresaux.AddCursor('auxRem')
*!*					lcXMLRemito = loresaux.Save('auxRem')
*!*				Endif
*!*			Else
*!*				*!*	Agrego el IdFact al xml de Remitos
*!*				If This.isok
*!*					*-- Armo un cursor con los resultados
*!*					lcEstructura = "prefrem I, nrorem I, particion I, cantparticion I, idtipocomp I, idb I, idfact I"
*!*					loresaux = CREATEOBJECT("cres")
*!*					loresaux.ReqFormats = "DS.ADO"
*!*					loresaux.DefaultTableType = "C"
*!*					loresaux.SetTableDef (0, , ,'auxRem', lcEstructura)
*!*					loresaux.Load(lcXMLRemito)
*!*					loresaux = NULL
*!*				Endif

*!*				If This.Isok
*!*					Select auxRem
*!*					With loRS
*!*					If .RecordCount > 0
*!*							.MoveFirst
*!*							Replace idfact WITH loRS.Fields("idfact").Value
*!*						Endif
*!*					EndWith
*!*				Endif

*!*				*!*	Con el cursor armo el XML del remito
*!*				IF This.Isok
*!*					loresaux = This.Global.GetResource()
*!*					*-- Indico que la tabla por default de la estructura auxiliar sera un cursor
*!*					loresaux.DefaultTableType = 'C'
*!*					loresaux.ReqFormats = 'TS.ATT'
*!*					loresaux.AddCursor('auxRem')
*!*					lcXMLRemito = loresaux.Save('auxRem')
*!*				Endif
*!*			Endif

	*-- invoca al componente transaccional y retorna
		If This.IsOk
			lcResult = This.InvocarT("t_InsertarFactExportacion", lcXml, lcXmlStock, lcXmlAsiento,lcXmlSAP)
		Endif

	*-- Devuelvo el número de secuencia
		If This.IsOk
			lcResult = RIGHT('00' + ALLTRIM(STR(This.IdTipoComp)),2) + "-" + RIGHT('0000' + ALLTRIM(STR(lnCC)),4) + "-" + RIGHT('00000000' + Alltrim(Str(This.idinterno)),8)
		Endif

	*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
		If This.UsaManliba
			This.EliminarTMP()
		Endif

		loRS 			= Null
		loRsArt 		= Null
		loRsVar 		= Null
		loRsSS 			= Null
		loRsTotalFijo 	= Null
		loRsTotalVar 	= Null
		LORSCONT		= Null
		LORESCC			= Null

		Return Iif(This.IsOk, lcResult , Null)
	EndFunc
	*===================================================================
	Function GenerarXMLAsientoFacturaExportacion (lnIdEmpOrigen,lnIdbAdmEmpOrigen,lnIdTipoCompDet,lnTotalFacturado,lnIVAExento,lnCP,lnIva , lnCuenta , lnImpInt, lnSubCuenta , lcTipo, lnIdbAdmON)
	*===================================================================
	** Jhon Valer - Baufest - Factura de exportacio
	** Modificacion: Trello 2152  22/02/2022  Jhon Valer Baufest    se invierte los campos texto y asignacion del detalle del asiento 
	
	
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
	Local lnidFact,	lnidTipoComp, lnidTipoCompDet, lcReferencia, lcTextoCab, lnCAI,	lnMoneda, ldFhConversion, lnTipoCambio,;
	lnNroAsiento, lnNroLinea, lnClaveCont, lcCuentaSAP, lnIdcuenta, lnIdCuentaSAP, lcSector, lcSeccion, lnIdSubCuenta,;	
	lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP, lcCME, lnDatIva 
*!*		If This.IsOk
*!*			loRS.Fields("FhImpContable").Value	= ldFhImpContable
*!*		ENDIF

	
	lnidFact = loRS.Fields("idfact").Value
	ldFhImpContable = loRS.Fields("FhImpContable").Value
	lnIdb = loRS.Fields("idb").Value
	lnidTipoComp =  loRs.Fields("IdTipoComp").Value
	lnidTipoCompDet = loRs.Fields("idtipocompdet").Value 
	lcReferencia = ''
	** Preguntar por el idDoc
	**lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(lnidTipoComp )),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(lnIdb))),4) + RIGHT('00000000'+ ALLTRIM(Str(lnidFact)),8)
	**lcTextoCab = 'SGC'+RIGHT('00'+ ALLTRIM(Str(lnidTipoComp )),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(lnIdb))),4) + RIGHT('00000000'+ ALLTRIM(Str(lnidFact)),8)
	
	** Trello 2152  22/02/2022 **************************************************
*!*		IF EMPTY(loRS.Fields("nrocarpeta").Value)
*!*			lcTextoDet = ''
*!*		else
*!*			lcTextoDet =  Alltrim(loRS.Fields("nrocarpeta").Value)
*!*		EndIf
	
	IF EMPTY(loRS.Fields("nrocarpeta").Value)
		lcAsignacion = ''
	else
		lcAsignacion =  Alltrim(loRS.Fields("nrocarpeta").Value)
	EndIf
	
	******************************************************************************
	
	
	lcTextoCab = ''
	lnCAI = 0
	lnMoneda = 1
	ldFhConversion = loRs.Fields("fhgeneracion").Value 
	lnTipoCambio = 1
	
	lnNroAsiento = 1
	lnNroLinea = 0
	lnClaveCont = 0
	lcCuentaSAP = ''
	lnIdcuenta = 0
	lnIdCuentaSAP = 0
	lcSector = ''
	lcSeccion = ''	
	lnIdSubCuenta = 0	
	**lcTexto = '/'
	lcCeCo = ''
	lcCeBe = 'X'
	
	** Trello 2152  22/02/2022 **************************************************
	**lcAsignacion = RIGHT('00'+ ALLTRIM(Str(lnidTipoComp )),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(lnIdb))),4) + RIGHT('00000000'+ ALLTRIM(Str(lnidFact)),8)
	lcTextoDet = RIGHT('00'+ ALLTRIM(Str(lnidTipoComp )),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(lnIdb))),4) + RIGHT('00000000'+ ALLTRIM(Str(lnidFact)),8)	
	
	******************************************************************************
	
	
	lcIdentImp = ''
	lcBaseImponible = ''
	lcCuentaSAP = ''
	lcCME = ''
	lnDatIva = 0
	ldFhDoc = loRs.Fields("fhgeneracion").Value 
	
	*-- Asientos Contables
	If This.IsOk
		With This.CrearNuevaEnt("ASCAsientoSAP")

			If Not Used("ASCAsientosCab")
				.AsientoVacio()
			Endif

			*--SEBA ASIENTO!!!!
			If This.IsOk
				This.AscCabSAPFactura(lnNroAsiento, ldFhDoc, lnIdb , lnidTipoCompDet,;
				ldFhImpContable,lcReferencia,lcTextoCab,lnCAI,lnMoneda,lnTipoCambio,ldFhConversion)	
			Endif
		
			
			
*!*				*--DEBE
*!*				If This.IsOk
*!*					This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
*!*					lnIdb,'MERCADERIA A ENTREGAR',lnIdcuenta,lnIdCuentaSAP ,lcSector,lcSeccion,lnIdSubCuenta,"D", ;
*!*					lnTotalFacturado , lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))			
*!*				Endif
*!*				
	Set Step On
			If loResSS.RecordCount > 0
				loResSS.MoveFirst 
				**lnNroLinea = lnNroLinea + 1
				DO While Not loResSS.Eof
 					lnImporte = loResSS.Fields("ImporteBase").Value 										
					lnSS	  = loResSS.Fields("SS").Value
					
					lnNroLinea = lnNroLinea + 1
					*--DEBE
					If This.IsOk
						This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
						lnIdb,'MERCADERIA A ENTREGAR',lnIdcuenta,lnIdCuentaSAP ,left(Alltrim(Str(lnSS)),1), Right(Alltrim(Str(lnSS)),1),lnIdSubCuenta,"D", ;
						lnImporte , lcTextoDet , lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))			
					EndIf
					
					lnNroLinea = lnNroLinea + 1
					*--HABER
					If This.IsOk
						This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
						lnIdb,'MERCADERIA',lnIdcuenta,lnIdCuentaSAP ,left(Alltrim(Str(lnSS)),1), Right(Alltrim(Str(lnSS)),1),lnIdSubCuenta,"H", ;
						lnImporte , lcTextoDet , lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))	
					Else
						Exit 
					EndIf
					loResSS.MoveNext 											
				EndDo
			EndIf
			
			
			


			If This.IsOk
				**loRes = This.Global.GetResource()
				**loRes.ReqFormats = 'DS.ADO'
				**loRes.AddCursor ("ASCAsientosCab", "ASCAsientosCab")
				**loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
				**lcXml = loRes.Save()
				lcXml = .PrepararInsertar()
				If .Err.Value <> 0
					This.Err.setnew( , .Err.Msg)
				Endif
			Endif
		Endwith
	Endif

	
	
	If Used("AscAsientoscab")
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
Function AscCabSAPFactura( lnNroAsc, ldFhDoc, lnIdb, lnIdTipoCompDet, ldFhImpContable, lcReferencia, lcTexto, lnCAI, lnMoneda, lnTipoCambio, ldFhConversion)
*===================================================================
	Select AscAsientoCab
	Append BLANK 
	Replace ;
		NroAsiento 		with lnNroAsc, ; 
		FhDoc			with ldFhDoc, ; 			
		Modulo 			with 'SGL',;
		IdbComp 		with lnIdb , ;
		IdTipoComp 		with This.IdTipoComp, ;			
		IdTipoCompDet 	with lnIdTipoCompDet, ;
		IdMov			with This.IdInterno, ;				
		FhImpCont		with ldFhImpContable, ; 						
		Referencia		with lcReferencia, ;				
		Texto			with lcTexto, ;				
		CAI				with lnCAI, ;				
		Moneda			with lnMoneda, ;				
		TipoCambio		with lnTipoCambio, ;				
		FhConversion	with ldFhConversion
		
	Return This.IsOk			
EndFunc
*=================================================================================================
*=============================================================================================
	Function t_InsertarFactExportacion(lcXml, lcXmlStock,lcXmlAsiento,lcXmlSAP)
	*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
	
	Local lnPrefijo, lnIdTipoCompDet, lnNumLegal
		Local lcXmlStockN, lcXmlSAP
		Local lcRet
		Local lcRetorno 

		lcRet = Null
		Set Step On
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			This.revalidar(betipovalinse)
		Endif

		If This.IsOk
			With This.Res.GetRS(This.NomTabla)
			
				If .RecordCount > 0
					lnIdTipoCompDet = .Fields("IdTipoCompDet").Value
					lnPrefijo		= .Fields("Prefijo").Value

					*--Solo para disco
					If .Fields("IdEmpresa").value = 1
						If Not Empty(lnPrefijo)
*!*							lnNumLegal = This.ObtenerNumeroLegal(lnPrefijo, lnIdTipoCompDet, .F., .F.)
							lnNumLegal = 0
						Endif
						If This.IsOk
							.Fields("NroFactura").Value	= lnNumLegal
						Endif
					Endif
				Endif
			Endwith
		Endif 
Set Step On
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

*!*			IF This.IsOk
*!*				This.ProcEjecutarRet("InsertarRemitos", lcXMLRemito, "auxRem")
*!*			EndIf
		
		If This.IsOk And Not Empty(lcXmlAsiento)
			With This.CrearNuevaEnt("ASCAsientoSAP")
				.InsertarAsientos(lcXmlAsiento)
				If Not .IsOk
					This.Err.SetFrom( .err, .err.value)
				Endif			
			EndWith	
		EndIf


	*-- Grabo estructura SAP
		If This.IsOk
			With This.CrearNuevaEnt("SAPCompEnvioCAB") 
				.InsertarN(lcXmlSAP)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			Endwith
		Endif

	*-- actualizo el stock si corresponde
		If This.IsOk And Not Empty(lcXmlStock)
			If This.XmlToRes(lcXmlStock)
*!*					With This.Res.GetRS("MoviStock")
*!*						If .RecordCount > 0
*!*							.MoveFirst
*!*							Do While Not .Eof
*!*								.Fields("NroComprobante").Value = Null
*!*								.MoveNext
*!*							Enddo
*!*							.updatebatch
*!*							.MoveFirst
*!*						Endif
*!*					Endwith
			Endif
			If This.IsOk
				This.Res.ReqFormats = 'TS.ATT'
				lcXmlStockN = This.Res.Save("MoviStock")
			Endif
			If This.IsOk And Not Empty(lcXmlStockN)
				This.InvocarOtraAPP( , "SGL", "MoviStock", "Insertar", lcXmlStockN, "MoviStock")
				If Not This.IsOk
					This.Err.SetFrom( This.Err, This.Err.Value)
				Endif
			Else
				This.Err.setnew( , "No se pudo generar el Xml para el movimmiento de stock" )
			Endif
		Endif

*!*			If This.IsOk
*!*				If This.Res.IsTable("CtaCteCliente")
*!*					Local loRsCtaCte
*!*						*--Actualizo si es que corresponde
*!*						
*!*						If This.IsOk
*!*							This.Res.ReqFormats = 'DS.ADO'
*!*							loRsCtaCte = this.res.getrs("CtaCteCliente")	
*!*	*!*						loRsCtaCte.Fields("NroCompExt").Value = PADL(ALLTRIM(lnPrefijo),4,"0") + Padl(ALLTRIM(Str(lnNumLegal)), 8, "0" )
*!*							loRsCtaCte.Fields("NroCompExt").Value = "0"
*!*							lcXmlCtaCte = This.Res.Save("CtaCteCliente")	
*!*						
*!*							*--Inserto en la CtaCte	
*!*							If This.isOk
*!*								With This.CrearNuevaEnt('CtaCteCliente')
*!*									.i_Insertar(lcXmlCtaCte)
*!*									If Not.IsOk
*!*										This.Err.SetFrom(.Err)
*!*									Endif
*!*								EndWith
*!*							Endif
*!*						Endif
*!*					loRsCtaCte = Null
*!*				Endif
*!*			ENDIF
		
		lcRetorno = " "
		IF !EMPTY(lnNumLegal)
			lcRetorno = ALLTRIM(lnPrefijo) + "-" + Padl(ALLTRIM(STR(lnNumLegal)), 8, "0" )
		ENDIF
		
		Return IIF(This.IsOk , lcRetorno , NUll)
	ENDFUNC
	
*=================================================================================================
	FUNCTION PublicarSIDOM(LnIdb,LnIdFact,LnIdTipoComp)
	*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
	*!*-------------------------------------------------
	*--Lee cabecera
	This.Leer(LnIdTipoComp, LnIdb, LnIdFact)

	*-- Lee detalle
	If This.IsOk
		With This.CrearSubEnt( This.nomsubent[1] )  && crea subentidad, le asocia Res, etc
			If Not .LeerN(LnIdTipoComp, LnIdb, LnIdFact)
				This.Err.SetFrom( .Err)
			Endif
		Endwith
	Endif
	

	
	ENDFUNC
*=================================================================================================
FUNCTION i_ModificarFactTercExport(lcxml)
*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
*!*------------------------------------------------------------------
		Local loRS As ADODB.RecordSet, loRsArt As ADODB.RecordSet, loRsFijo As ADODB.RecordSet
		LOCAL lcxmlMovStock
		Local lcResult
		Local lnIdb, lcPD, lnCC
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		
		IF this.isok
			loRS 		= This.Res.GetRS("ComprobaTer")
			loRsArt 	= This.Res.GetRS("ComproTerArti")
		ENDIF
		
		If This.IsOk And loRS.RecordCount > 0
			lnIdb = loRS.Fields("Idb").Value
		ENDIF
		
		IF This.IsOk
			loResCC = CREATEOBJECT("CRES")
			loResCC.ReqFormats = 'DS.ADO'
			loResCC.DefaultTableType = 'C'
			LoResCC.SetTableDef (0, , ,"CC", "idb I, cc I, PD c(1)")
			lcXmlCC = This.InvocarOtraAPP( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)	
			loResCC = NULL
		ENDIF
			
		IF This.IsOk
			SELECT CC
			Count For Not Deleted() To lnTotalCC
			IF lnTotalCC > 0
				SELECT CC
				LOCATE FOR idb = lnidb
				IF FOUND()
					lnCC = CC.CC
					lcPD = CC.PD
				ENDIF
			ENdif
		ENDIF
		
		CREATE CURSOR ComproTerArti(Idb I, Id I, Scanning C(20), UxB I, Cantidad N(15,3), Kilos N(18,3))
		loResStock = This.Global.GetResource()
		loResStock.ReqFormats = 'DS.ADO'
		loResStock.DefaultTableType = 'C'
		loResStock.AddCursor('ComproTerArti')
		SET STEP on 	
		*!* Trello 1961: Solo validar cantidades de arts. modificados
		IF This.IsOk
			WITH This.Crearnuevaent("FacComprobaTerArti")
				lcFactDet = .ListarFactDetalle(loRS.Fields("IdTipoComp").Value, loRS.Fields("Idb").Value, loRS.Fields("IdFact").Value)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				ELSE
					IF ISNULL(lcFactDet) OR EMPTY(lcFactDet) OR '<FactDetalle></FactDetalle>' $ lcFactDet
						This.Err.SetNew(-1, "Error al modificar")
					ELSE
						IF This.IsOK
							loFactDet = CreateObject("cRes")
							loFactDet.DefaultTableType = 'C'	
							loFactDet.SetReqFormats('TS.ATT')
							loFactDet.setTableDef(0,,,"FactDetalle","IdTipoComp I, Idb I, IdFact I, Id I, Scanning C(20), UxB I, Cantidad N(15,3), Kilos N(18,3)")	
							loFactDet.load(lcFactDet)
							loFactDet.Release()
							loFactDet = null
						ENDIF
					ENDIF
				ENDIF
			ENDWITH
		ENDIF
		 
		CREATE CURSOR ArtsAgregados(Idb I, Id I, Scanning C(20), UxB I, Cantidad N(15,3), Kilos N(18,3))
		
		IF This.IsOk
			Do While (Not loRsArt.Eof)
				If loRsArt.EditMode = 1
					SELECT ComproTerArti
					APPEND BLANK
					Replace Idb WITH loRsArt.Fields('Idb').Value
					Replace Id WITH loRsArt.Fields('Id').Value
					Replace Scanning WITH loRsArt.Fields('Scanning').Value
					Replace UxB WITH loRsArt.Fields('UxB').Value
					Replace Cantidad WITH loRsArt.Fields('Cantidad').Value
					Replace Kilos WITH loRsArt.Fields('Kilos').Value
				ENDIF
				IF loRsArt.EditMode = 2
					INSERT INTO ArtsAgregados ;
					VALUES(loRsArt.Fields('Idb').Value,loRsArt.Fields('Id').Value,loRsArt.Fields('Scanning').Value,loRsArt.Fields('UxB').Value,;
							loRsArt.Fields('Cantidad').Value,0)
				ENDIF
				loRsArt.MoveNext
			ENDDO
		ENDIF
		SET STEP ON
		IF This.IsOK
			*!* Tiene que validar la diferencia
			SELECT A.Idb,A.Id,A.Scanning,A.UxB,IIF(A.Cantidad>B.Cantidad,A.Cantidad-B.Cantidad,0)as Cantidad, ;
					0 as Kilos ;
			FROM ComproTerArti A ;
			LEFT JOIN FactDetalle B ON A.Id = B.Id AND A.Scanning = B.Scanning AND A.UxB = B.UxB ;
			WHERE (A.Cantidad <> B.Cantidad);
			UNION ALL ;
			SELECT * FROM ArtsAgregados ;
			INTO CURSOR ComproTerArti readwrite
			
			loResStock.addcursor("ComproTerArti")
			lcXmlStockValidar = loResStock.save("ComproTerArti") &&Articulos a validar stock
		ENDIF
		
		*-- valida
		If This.IsOk 
			This.Validar( beTipoValModi)
		EndIf 

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.ControlStock(lcXmlStockValidar,lnIdb,lcPD)
		EndIf 
		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "U")
		EndIf
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValModi)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.ModificarTmp()
			EndIf
		EndIf
		Set Step On
		
		*-- invoca al componente transaccional y retorna
		If This.IsOk 
			lcResult = This.InvocarT("t_ModificarFacturaExportacion", lcXml,loRS.Fields("IdTipoComp").Value, loRS.Fields("Idb").Value, loRS.Fields("Idfact").Value )
		EndIf 
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		ENDIF
		
		Return Iif(This.IsOk, lcResult, Null)
ENDFUNC

*===============================================================================================================
	FUNCTION GenerarXMLEstructuraSAPxModif(lcOrigen, LcNroCliente, lcNroSucursal)
	*---------------------------------------------------------------------------------------------------------------	
	*-- 
	*===============================================================================================================
		LOCAL loRs, loRsArt, loRsSAPCab, loRsSAPDet, loRsFijo
		LOCAL loRes
		LOCAL lcXmlSAP, lcXmlIdb
		LOCAL lcIdTipoBocaCont, lnCC, lnRegionAdm, lcIdFuncionCont, lcNroContable, lcEstado
		Local LCXMLCC, LCESTRUCTURA, LNID
		
		If lcOrigen = ESTADO_TELEGRAMA &&"I"
			lcEstado = ESTADO_TELEGRAMA
		Else
			lcEstado = ESTADO_PENDIENTE_ENVIO
		Endif

		IF this.IsOk			
			loRS 	 = This.Res.GetRS(This.NomTabla)
			loRsArt  = This.Res.GetRS("ComproTerArti")
			*loRsCont = This.Res.GetRS("Comprotertotalcont")
			** Alejandro Valente 20/09/2006
			** Aca traigo Iva Exento e Impuestos Internos
			loRsFijo = This.Res.GetRS("ComproTerArtiFijo")
		ENDIF

		*-- Tomo el idtipo del idbcontable y el CC del idb
		IF This.IsOk
			
			*-- En el cursor meto los dos idbs y hago el distinct para consultar la menor cantidad
			*-- de registros posibles
			CREATE CURSOR idb (idb int)
			SELECT idb 			
*!*					APPEND BLANK 
*!*					Replace idb with loRsCont.fields("idbcontable").value	
				APPEND BLANK
				Replace idb WITH loRs.fields("Idb").value
			SELECT DISTINCT idb FROM idb INTO CURSOR idb readwrite
*			SELECT DISTINCT idb as idbdesde, idb as idbhasta FROM idb INTO CURSOR idb readwrite
			
			*-- Armo el XML de los Idbs
			loRes = CREATEOBJECT("cres")
			loRes.ReqFormats = "TS.ATT"
			loRes.DefaultTableType = "C"
			LoRes.AddCursor("idb")
			lcXMLIdb = LoRes.save()
			LoRes = NULL
			USE IN idb

			*-- Llamo a servicio de MNL para traer los datos de los Idbs
			IF USED("CC")
				USE IN CC
			ENDIF
			*lcXmlCC = This.InvocarOtraAPP( , "MNL", "CC", "ListarxXmlIdb", lcXMLIdb, "idb")
			lcXmlCC = This.InvocarOtraAPP( , "MNL", "CC", "ListarFuncionxXml", lcXMLIdb, "idb")
			
			*-- Armo un cursor con los resultados
			lcEstructura = "Idb I, CC I, ccfunc C(1), nrocontable I"
			loRes = CREATEOBJECT("cres")
			loRes.ReqFormats = "DS.ADO"
			loRes.DefaultTableType = "C"
			loRes.SetTableDef (0, , ,'CC', lcEstructura)
			LoRes.Load(lcXmlCC)
			LoRes = NULL
			
			*-- Tomo los datos necesarios para cada idb
			IF USED("CC")
				IF RECCOUNT("CC") > 0
					SELECT CC
					SCAN
*!*							IF CC.idb = loRsCont.fields("idbcontable").value
*!*								*lcIdTipoBocaCont = CC.IdTipo
*!*								lcIdFuncionCont = CC.ccfunc
*!*							ENDIF
						IF cc.idb = loRs.fields("Idb").value
							lnCC = CC.CC && Se usa para armar el NroComprobante
							lcIdFuncionCont = CC.ccfunc
							lcNroContable = CC.NroContable
						endif
					ENDSCAN
				ENDIF
				USE IN CC
			ENDIF
		ENDIF
		
*!*			*-- Traigo la región administrativa
*!*			IF This.IsOk
*!*				CREATE CURSOR idb (idb int)
*!*				SELECT IDB 			
*!*				APPEND BLANK 
*!*				Replace idb with loRs.fields("idb").value			
*!*				
*!*				loRes = CREATEOBJECT("cres")
*!*				loRes.ReqFormats = "TS.ATT"
*!*				loRes.DefaultTableType = "C"
*!*				LoRes.AddCursor("idb")
*!*				lcXMLIdb = LoRes.save()
*!*				USE IN Idb
*!*				LoRes = NULL
*!*				lcXmlRegAdm = This.InvocarOtraAPP( , "MNL", "RegAdmin", "ListarxIdbXml", lcXMLIdb, "idb")
*!*			ENDIF
*!*			
*!*			IF This.IsOk
*!*				lcEstructura = "IDB I, IdEmpresa I, idRegionCom I, RegionComDescrip C(30), idRegionAdm N(8,2), RegionAdmDescrip C(30)"
*!*				
*!*				LoRes = CREATEOBJECT("Cres")
*!*				loRes.ReqFormats = "DS.ADO"
*!*				LoRes.DefaultTableType = "C"
*!*				LoRes.SetTableDef(0, , ,'idb', lcEstructura)
*!*				LoRes.Load(lcXmlRegAdm)
*!*				LoRes = NULL
*!*				
*!*				lnRegionAdm = idb.idregionadm
*!*				
*!*				USE IN idb
*!*			ENDIF

		IF This.IsOk
			LoRes = CREATEOBJECT("Cres")
			loRes.ReqFormats = "DS.ADO"
			
			With This.CrearNuevaEnt("SAPCompEnvioCAB", loRes)
				.NuevoCompleto()

				IF This.IsOk
					loRsSAPCab = loRes.getRs("SAPCompEnvioCAB")
					loRsSAPDet = loRes.getRs("SAPCompEnvioDET")
				ENDIF

				IF This.IsOk
					loRsSAPcab.Fields("NroSolicitud").Value		= "0"
					loRsSAPcab.Fields("Idb").Value				= loRs.fields("Idb").value
					loRsSAPcab.Fields("IdNumero").value			= loRs.Fields("IdFact").value
					loRsSAPcab.Fields("IdTipocomp").Value		= loRs.fields("IdTipoComp").value					
					loRsSAPcab.Fields("OrigenSolicitud").Value	= lcOrigen
					loRsSAPcab.Fields("IdEmpresa").Value		= loRs.fields("IdEmpresa").value
					loRsSAPcab.Fields("IdRegion").Value			= loRs.fields("IdRegion").value&&lnRegionAdm
					loRsSAPcab.Fields("TipoComp").Value			= loRs.fields("IdTipoComp").value
					loRsSAPcab.Fields("FhGeneracion").Value		= loRs.fields("FhGeneracion").value
					loRsSAPcab.Fields("NroComprobante").Value	= RIGHT("00" + LTRIM(STR(loRs.fields("IdTipoComp").value)),2) + RIGHT("0000" + LTRIM(STR(lnCC)),4) + RIGHT("00000000" + LTRIM(STR(loRs.Fields("IdFact").value)),8)
					loRsSAPcab.Fields("NroCliente").Value		= LcNroCliente
					loRsSAPcab.Fields("NroDocCliente").Value	= loRs.fields("NroDocumento").value
					loRsSAPcab.Fields("NroSucursal").Value		= lcNroSucursal
					*-- En el campo TipoBocaCont se enviará la función contable del cc.
*					loRsSAPcab.Fields("IdTipoBocaCont").Value	= lcIdTipoBocaCont
					loRsSAPcab.Fields("IdTipoBocaCont").Value	= lcIdFuncionCont
					loRsSAPcab.Fields("IdbContable").Value		= lcNroContable && loRs.fields("Idb").value && loRsCont.fields("idbcontable").value
					loRsSAPcab.Fields("Observaciones").Value	= LEFT(loRs.fields("Observaciones").value,132)
					loRsSAPcab.Fields("PrefijoREF").Value		= "0"
					loRsSAPcab.Fields("ComprobanteREF").Value	= "0"
					loRsSAPcab.Fields("TipoCompREF").Value		= "0"
					loRsSAPcab.Fields("Estado").Value			= lcEstado
				ENDIF
				
				IF This.IsOk
					loRsArt.MoveFirst
					Do While (Not loRsArt.Eof)
						loRsSAPDet.AddNew
						loRsSAPDet.Fields("NroSolicitud").Value		= "0"
						loRsSAPDet.fields("id").value				= loRsArt.fields("Id").value
						loRsSAPDet.fields("cantidad").value			= IIF(loRsArt.fields("cantidad").value = 0, loRsArt.fields("Kilos").value, loRsArt.fields("cantidad").value)
						loRsSAPDet.fields("costounitario").value	= loRsArt.fields("costounitario").value
						** Alejandro Valente 20/09/2006: 
						** Agrego Impuestos Internos e Iva Exento
						lnId = loRsArt.Fields("Id").Value
						loRsFijo.Filter = 'Id= ' + Transform(lnId)
						IF loRsFijo.RecordCount > 0
							loRsSAPDet.fields("impint").value		= loRsFijo.fields("impintimp").value
							loRsSAPDet.fields("ivaexento").value	= loRsFijo.fields("ivaexentoimp").value
						ENDIF
						loRsFijo.Filter = ""
						loRsArt.MoveNext
					ENDDO
				ENDIF

				IF This.IsOk
					loRsSAPcab.UpdateBatch
					loRsSAPdet.UpdateBatch
					lcXmlSAP = loRes.save()
					If .Err.Value <> 0
						This.Err.setnew( , .Err.Msg)
					ENDIF
				ENDIF
			ENDWITH
		ENDIF
		
		loRsSAPDet 	= NULL
		loRsSAPcab 	= NULL
		loRS 		= NULL
		loRSArt		= NULL
		loRsFijo	= NULL
		loRes		= NULL
		
		Return Iif(This.IsOk, lcXmlSAP, Null)
		
	ENDFUNC

*===============================================================================================================
FUNCTION i_PublicarSIDOM(lnIdTipoComp,lnIdb,lnIdMov,lcBloqueo)
*!* Creado: M.Yoo - 24/03/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
	LOCAL lcXmlDocSIDOM, lcXmlMensaje, lcRespMensaje, lcRespNroOperacion, lcResponse
	LOCAL loDocSIDOM as MSXML2.IXMLDOMDocument2
	&&LOCAL lcResponse as MSXML2.IXMLDOMDocument2
	 
	ResMensaje = this.Global.GetResource()
	ResMensaje.SetReqFormats('TS.ATT')
	ResMensaje.DefaultTableType = 'C'
	ResMensaje.SetTableDef(0,,,'DocumentoSIDOM',"NroSecuencia C(17),NroCarpeta C(50),CC I,Organizacion I,NroCliente I,NombreCliente C(40),Cuit C(20),Solicitante C(20),"+;
												"Fecha C(10),TipoDocumento C(3),Moneda C(3),MontoTotal Y,"+;
												"DOC_TYPE C(4),DISTR_CHAN I, DIVISION C(2),Application C(7),Country C(2),BusinnessUnit C(2)")
	ResMensaje.SetTableDef(1,,,'DocumentoSIDOMDet',"Scanning C(20),Descripcion C(254),UnidadMedida C(2),Cantidad N(18,3),Peso N(15,3),Importe Y,MontoTotal Y,SS_SAP I,"+;
													"CodigoSAP C(18),CecoCebe C(10)")	
		
	This.res.reset()
	This.res.SetReqFormats('TS.ATT')
	This.res.DefaultTableType = 'C'

	*!*Traigo los datos necesarios para crear el mensaje
	IF This.ProcListar("GenerarMjeSIDOM",lnIdTipoComp,lnIdb,lnIdMov)
		lcXmlDocSIDOM = This.Res.Save()
		If !This.IsOk
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		ENDIF
	ELSE
		This.Err.SetFrom(.Err, .Err.Value)
	ENDIF 
		
	IF This.IsOk	
		ResMensaje.Load(lcXmlDocSIDOM)
		If !ResMensaje.IsOk
			This.Err.SetFrom(ResMensaje.Err)
		EndIf
	ENDIF
	
	
		SET STEP ON
	IF USED("DocumentoSIDOM") AND USED("DocumentoSIDOMDet")
		IF RECCOUNT("DocumentoSIDOM")<0 OR RECCOUNT("DocumentoSIDOMDet")<0
			This.Err.SetNew(-1,'Faltan datos para realizar la publicación')	
		ELSE
			IF EMPTY(DocumentoSIDOM.NroCarpeta) OR ISNULL(DocumentoSIDOM.NroCliente) OR EMPTY(DocumentoSIDOM.Cuit)
				This.Err.SetNew(-1,'NroCliente/Cuit/NroCarpeta faltantes')	
			ENDIF
		ENDIF
	ENDIF
	
	IF This.IsOk
		loDocSIDOM = This.PrepararMensajeSIDOM(lcBloqueo)
	ENDIF
	
	*!*Invoco al webservice
	IF This.IsOk
		lcResponse = This.InvocarWebSvcSIDOM("","grabarDocRequest",loDocSIDOM,"1")
	ENDIF
	SET STEP ON
	
	*!*Control de errores y log en FACdLogSIDOM
	IF This.IsOk AND NOT ISNULL(lcResponse)
 		lcRespMensaje = Substr(lcResponse,At('<ws:Mensaje>',lcResponse))
		lcRespMensaje = Left(lcRespMensaje ,At('</',lcRespMensaje )-1)
		lcRespMensaje = Substr(lcRespMensaje ,At('>',lcRespMensaje )+1)
 			
 		lcRespNroOperacion = Substr(lcResponse,At('<ws:Codigo>',lcResponse))
 		lcRespNroOperacion = Left(lcRespNroOperacion ,At('</ws:Codigo>',lcRespNroOperacion )-1)
 		lcRespNroOperacion = Substr(lcRespNroOperacion ,At('>',lcRespNroOperacion )+1)
 			
 		lcMensaje = "Codigo: "+lcRespNroOperacion+'. '+lcRespMensaje
 		lnCodigo = INT(VAL(lcRespNroOperacion))
 		IF lcRespNroOperacion == '000' &&Salió todo OK
 			IF !This.ProcEjecutar("InsertarLogSIDOM",lnIdTipoComp,lnIdb,lnIdMov,lnCodigo,lcMensaje)
 				This.err.SetNew(This.err.value,This.err.msg)
 			ENDIF
 			IF This.IsOk
	 			IF lcBloqueo == 'S'
		 			This.CambiarEstadoSidom(lnIdTipoComp,lnIdb,lnIdMov,'B')
	 			ELSE
	 				This.CambiarEstadoSidom(lnIdTipoComp,lnIdb,lnIdMov,'T')
	 			ENDIF
	 		ENDIF	
 		ELSE
 			IF lcRespNroOperacion == '002' &&Problemas en SIDOM
 				This.ProcEjecutar("InsertarLogSIDOM",lnIdTipoComp,lnIdb,lnIdMov,lnCodigo,lcMensaje)
 				lcError = 'Error al publicar. ' + lcMensaje
 				This.err.SetNew(This.err.value,lcErrror)
 			ELSE
 				This.ProcEjecutar("InsertarLogSIDOM",lnIdTipoComp,lnIdb,lnIdMov,lnCodigo,lcMensaje)
 				lcError = 'Error al publicar. ' + lcMensaje	
 				This.err.SetNew(This.err.value,lcError)
 			ENDIF
 		ENDIF
	ELSE &&Problemas 
		lcRespMensaje = Alltrim(This.Err.msg)
		IF !This.ProcEjecutar("InsertarLogSIDOM",lnIdTipoComp,lnIdb,lnIdMov,1001,lcRespMensaje) &&Los errores del integrador los defino con el 1001
 			This.err.SetNew(This.err.value,This.err.msg)
 		ENDIF	
	ENDIF 

	RETURN IIF(This.IsOk,'',null) 
	
ENDFUNC 

*===============================================================================================================
FUNCTION PrepararMensajeSIDOM(lcBloqueo)
*!* Creado: M.Yoo - 24/03/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	LOCAL loDoc as MSXML2.IXMLDOMDocument2
*!*		LOCAL loNode1 as MSXML2.IXMLDOMNode	
*!*		Local loNode2 as MSXML2.IXMLDOMNode
*!*		Local loNode4 as MSXML2.IXMLDOMNode
*!*		Local loNode3 as MSXML2.IXMLDOMNode
*!*		Local loNode5 as MSXML2.IXMLDOMNode
*!*		LOCAL loNode6 as MSXML2.IXMLDOMNode
*!*		LOCAL loNode7 as MSXML2.IXMLDOMNode
*!*		LOCAL loNode8 as MSXML2.IXMLDOMNode
*!*		LOCAL loNode9 as MSXML2.IXMLDOMNode
	LOCAL lcNspc,cabecera
	LOCAL NroItem, posicion


	SELECT DocumentoSIDOM
	loDoc = CreateObject("MSXML2.DomDocument")
	lcNspc = ''
	lcNspcEbm = 'http://xmlns.cencosud.corp/Cencosud/MessageHeader'
	lcNspcGrabarDocReq = 'http://xmlns.cencosud.corp/Cencosud/ws_RegistrationUpdating'
	lcNspcSender = 'http://xmlns.cencosud.corp/Core/EBM/Common/EBM'
	loRoot = loDoc.appendChild(loDoc.createNode(1,"SIDOM", lcNspc))
	loRoot9 = loRoot.appendChild(loDoc.createNode(1,"grabarDocRequest", lcNspcGrabarDocReq))
	loRoot7 = loRoot9.appendChild(loDoc.createNode(1,"EBMHeaderRq", lcNspcEbm))
	loRoot8 = loRoot7.appendChild(loDoc.createNode(1,"Sender", lcNspcSender))
	loNode38 = loRoot8.appendChild(loDoc.createNode(1,"Application", lcNspcSender))
	loNode39 = loRoot8.appendChild(loDoc.createNode(1,"Country", lcNspcSender))
	loNode40 = loRoot8.appendChild(loDoc.createNode(1,"BusinessUnit", lcNspcSender))
	loRoot10 = loRoot9.appendChild(loDoc.createNode(1,"grabaDoc", lcNspcGrabarDocReq ))
	loNode42 = loRoot10.appendchild(loDoc.createnode(1,"Token",lcNspcGrabarDocReq ))
	loNode1 = loRoot10.appendchild(loDoc.createnode(1,"Cuit",lcNspcGrabarDocReq ))
	loRoot2 = loRoot10.appendchild(loDoc.createnode(1,"Documentos",lcNspcGrabarDocReq ))
	loRoot3 = loRoot2.appendChild(loDoc.createNode(1,"Documento", lcNspcGrabarDocReq ))
	loNode2 = loRoot3.appendChild(loDoc.createNode(1,"IdExt", lcNspcGrabarDocReq ))
	loNode3 = loRoot3.appendChild(loDoc.createNode(1,"Numero", lcNspcGrabarDocReq ))
	loNode4 = loRoot3.appendChild(loDoc.createNode(1,"CodigoProveedor", lcNspcGrabarDocReq ))
	loNode5 = loRoot3.appendChild(loDoc.createNode(1,"NombreProveedor", lcNspcGrabarDocReq ))
	loNode6 = loRoot3.appendChild(loDoc.createNode(1,"Fecha", lcNspcGrabarDocReq ))
	loNode7 = loRoot3.appendChild(loDoc.createNode(1,"Tipo", lcNspcGrabarDocReq ))
	loNode8 = loRoot3.appendChild(loDoc.createNode(1,"Moneda", lcNspcGrabarDocReq ))
	loNode9 = loRoot3.appendChild(loDoc.createNode(1,"MontoTotal", lcNspcGrabarDocReq ))
	
 
	loNode10 = loRoot3.appendChild(loDoc.createNode(1,"CamposPers", lcNspcGrabarDocReq ))
	loNode44 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode11 = loNode44.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode12 = loNode44.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	loNode52 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode13 = loNode52.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode14 = loNode52.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	loNode53 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode15 = loNode53.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode16 = loNode53.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	loNode54 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode17 = loNode54.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode18 = loNode54.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	loNode55 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode19 = loNode55.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode20 = loNode55.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	loNode56 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
	loNode47 = loNode56.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
	loNode48 = loNode56.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	
	IF (lcBloqueo == 'S')
		loNode43 = loNode10.appendChild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
		loNode57 = loNode43.appendChild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
		loNode58 = loNode43.appendChild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
	ENDIF
			
	*!*Cargo los datos de la cabecera
	loNode38.text = DocumentoSIDOM.Application
	loNode39.text = DocumentoSIDOM.Country
	loNode40.text = DocumentoSIDOM.BusinnessUnit
	loNode1.text = ALLTRIM(DocumentoSIDOM.Cuit) &&Se manda el cuit de Cencosud 
	loNode2.text = DocumentoSIDOM.NroSecuencia
	loNode3.text = ALLTRIM(DocumentoSIDOM.NroCarpeta)
	loNode4.text = DocumentoSIDOM.NroCliente
	loNode5.text = ALLTRIM(DocumentoSIDOM.NombreCliente)
	loNode6.text = DocumentoSIDOM.Fecha
	loNode7.text = DocumentoSIDOM.TipoDocumento
	loNode8.text = DocumentoSIDOM.Moneda
	loNode9.text = DocumentoSIDOM.MontoTotal
	IF (lcBloqueo == 'S')
		loNode57.text = "Estado Envio"
		loNode58.text = 'B' &&Si se bloquea, se le manda una B en el mensaje para desbloquear a SIDOM
	ENDIF 
	loNode11.text = 'TIPO DE DOCUMENTO'
	loNode12.text = DocumentoSIDOM.DOC_TYPE
	loNode13.text = 'ORG. VENTA' &&Debe ir el nombre tal cual, sino SIDOM no lo entiende
	loNode14.text = DocumentoSIDOM.Organizacion
	loNode15.text = 'CANAL DISTRIBUCION' &&Debe ir el nombre tal cual, sino SIDOM no lo entiende
	loNode16.text = DocumentoSIDOM.DISTR_CHAN
	loNode17.text = 'DIVISION'
	loNode18.text = DocumentoSIDOM.DIVISION
	loNode19.text = 'PLANTA'
	loNode20.text = DocumentoSIDOM.CC &&Agregar el CC de la sugerencia
	loNode47.text = 'SOLICITANTE'
	loNode48.text = ALLTRIM(DocumentoSIDOM.Solicitante)
		
	loRoot4 = loRoot3.appendChild(loDoc.createNode(1,"Detalles", lcNspcGrabarDocReq ))	
	*!*Detalle
	SELECT DocumentoSIDOMDet
	pos = 10
	NroItem = 1
	SCAN
		
		loRoot6 = loRoot4.appendChild(loDoc.createNode(1,"Detalle", lcNspcGrabarDocReq ))
		loNode21 = loRoot6.appendChild(loDoc.createNode(1,"AccionReg", lcNspcGrabarDocReq ))
		loNode22 = loRoot6.appendChild(loDoc.createNode(1,"Item", lcNspcGrabarDocReq ))
		loNode23 = loRoot6.appendchild(loDoc.createNode(1,"Codigo", lcNspcGrabarDocReq))
		loNode24 = loRoot6.appendChild(loDoc.createNode(1,"Denominacion", lcNspcGrabarDocReq ))
		loNode27 = loRoot6.appendchild(loDoc.createNode(1,"UnidadMedida", lcNspcGrabarDocReq ))
		loNode28 = loRoot6.appendchild(loDoc.createNode(1,"Cantidad", lcNspcGrabarDocReq ))
		loNode29 = loRoot6.appendchild(loDoc.createNode(1,"Peso", lcNspcGrabarDocReq ))
		loNode30 = loRoot6.appendchild(loDoc.createNode(1,"Importe", lcNspcGrabarDocReq ))
		loNode41 = loRoot6.appendchild(loDoc.createNode(1,"MontoTotal", lcNspcGrabarDocReq ))
		loRoot31 = loRoot6.appendchild(loDoc.createNode(1,"CamposPers", lcNspcGrabarDocReq ))
		loRoot32 = loRoot31.appendchild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
		loNode49 = loRoot31.appendchild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
		loNode34 = loNode49.appendchild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
		loNode35 = loNode49.appendchild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
		loNode50 = loRoot31.appendchild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
		loNode36 = loNode50.appendchild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
		loNode37 = loNode50.appendchild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))
		loNode51 = loRoot31.appendchild(loDoc.createNode(1,"Campo", lcNspcGrabarDocReq ))
		loNode45 = loNode51.appendchild(loDoc.createNode(1,"Nombre", lcNspcGrabarDocReq ))
		loNode46 = loNode51.appendchild(loDoc.createNode(1,"Valor", lcNspcGrabarDocReq ))										

		loNode22.text = NroItem
		loNode23.text = ALLTRIM(DocumentoSIDOMDet.CodigoSAP)
		loNode24.text = ALLTRIM(DocumentoSIDOMDet.Descripcion)
		loNode27.text = DocumentoSIDOMDet.UnidadMedida
		loNode28.text = DocumentoSIDOMDet.Cantidad
		loNode29.text = DocumentoSIDOMDet.Peso
		loNode30.text = DocumentoSIDOMDet.Importe
		loNode41.text =	DocumentoSIDOMDet.MontoTotal
		loNode34.text =	'SS_SAP'
		loNode35.text =	DocumentoSIDOMDet.SS_SAP
		loNode36.text =	'CeBe'
		loNode37.text = ALLTRIM(DocumentoSIDOMDet.CecoCebe)&&CAMPO DE	 UNA BD
		loNode45.text = 'Posición' &&Cuestion de SAP, es la posicion que manejan va de 10 en 10
		loNode46.text = pos
		
		pos = pos+10
		NroItem = NroItem + 1
	ENDSCAN

	RETURN IIF(This.IsOk,loRoot9,null)
	
ENDFUNC
*===================================================================
FUNCTION CambiarEstadoSidom(LndTipoComp, LnIdb, LnIdfact, LcEstado)
*!* Creado: J.Valer - 10/03/2021 - Trello 1680: Generar log de Estado de Publicaciones a SIDOM     
*!* Creado: J.Valer - 10/03/2021 - Trello 1683: Visualizar estados de la Publicacion en la pantalla
If Not This.procejecutar( "CambiarEstado", LndTipoComp, LnIdb, LnIdfact, LcEstado)
	This.Err.setnew(-1, 'No se pudo cambiar el estado de la Factura')
ENDIF

Return Iif(This.IsOk, '', Null)

ENDFUNC
*===================================================================
Function InvocarWebSvcSIDOM(lcUrlIniKey, lcSOAPAction, lvP1,lcParametro)
*!* Creado: M.Yoo - 24/03/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCantPar, lcUrl, lcEnvelope, lcReturn, lcReturnEnvelope, lcErrorSOAP, lcErrorCodeSOAP
		Local lcEnvelopeNodeName, lcBodyNodeName, lcFirstChildBaseName, lcFirstChildPrefix
		Local loApi, loRequest, loSB, loNode
		Local loHTTP, loReturn, loBody
		Local lnIndex
		LOCAL lcEndPoint
		
		*!* Se parametrizo el endpoint del WebService
		With This.CrearSubEnt("parametrosimp") 
			lcEndPoint = .ObtenerParam(24)
				If NOT .IsOk
					This.Err.Setfrom( .err, .err.value )
				EndIf	
		ENDWITH
		
		lcReturn = ""
		lnCantPar = Pcount()
		
		loApi = CreateObject("wwApi")
		lcUrl = lcEndPoint
		loApi = Null
		
		If IsNull(lcUrl) Or Empty(lcUrl)
			This.Err.SetNew(-1, "Error al llamar WebService, no existe la entrada en el .INI.")
		EndIf
		
		*-- Validate parameters
		If This.IsOk
			If lnCantPar = 4
				If Vartype(lvP1) = "O"
					*-- Controla si el parametro es de tipo XMLDOM
					If Type("lvP1.NodeType") = "N"
						loRequest = lvP1
					Else
						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
					EndIf
				Else
					This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
				EndIf
			EndIf
		EndIf
		SET STEP ON
		If This.IsOk
			*-- Create the SOAP Envelope
			loSB = CreateObject("cStringBuilder")
			loSB.Append("<?xml version='1.0' encoding='utf-8'?>")
			loSB.Append("<soap:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/'>")
			loSB.Append("<soap:Body>")
			If lnCantPar = 4			
				loSB.Append(loRequest.xml)
			EndIf
			loSB.Append("</soap:Body></soap:Envelope>")
			lcEnvelope = loSB.GetString()
			loSB = Null
	        
			*-- Create ServerXMLHTTP object
			loHTTP = This.Err.Eval("CreateObject('MSXML2.ServerXMLHTTP')")
		EndIf
		
		If This.IsOk
			*-- Set Timeouts
			This.Err.Do("lvP1.setTimeouts(150000, 150000, 150000, 150000)", loHTTP)
		EndIf
		
		If This.IsOk
			*-- Initializes the request
			This.Err.Do("lvP1.open('POST', lvP2, .F.)", loHTTP, lcUrl)
		EndIf
		
		If This.IsOk
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('Content-Type', 'text/xml; charset=utf-8')", loHTTP)
		EndIf
		
		If This.IsOk And Not IsNull(lcSOAPAction) And Not Empty(lcSOAPAction)
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('SOAPAction', lvP2)", loHTTP, lcSOAPAction)
		EndIf
		
		If This.IsOk
			*-- Make the SOAP call
			This.Err.Do("lvP1.send(lvP2)", loHTTP, lcEnvelope)
		EndIf
		
		If This.IsOk
			*-- Get the return envelope
			lcReturnEnvelope = This.Err.Eval("lvP1.responseText", loHTTP)
			If This.IsOk And Not "http://schemas.xmlsoap.org/soap/envelope/" $ lcReturnEnvelope
				This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
			EndIf
		EndIf
		
		If This.IsOk
			*-- Create DOMDocument object
			loReturn = This.Err.Eval("CreateObject('MSXML2.DOMDocument')")
			
			*-- Load the return envelope into a DOM
			If This.IsOk And This.Err.Eval("lvP1.loadXML(lvP2)", loReturn, lcReturnEnvelope)
				lcEnvelopeNodeName = loReturn.documentElement.nodeName
				
				*-- Search Body
				If loReturn.documentElement.hasChildNodes() = .T.
					For lnIndex = 0 To loReturn.documentElement.childNodes.length
						If ":Body" $ loReturn.documentElement.childNodes(lnIndex).nodeName
							loBody = loReturn.documentElement.childNodes(lnIndex)
							lcBodyNodeName = loReturn.documentElement.childNodes(lnIndex).nodeName
							Exit
						EndIf
					EndFor
					If Empty(lcBodyNodeName)
						This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
					EndIf
				EndIf
				
				If This.IsOk
					lcReturn = This.Err.Eval("lvP1.selectSingleNode('" + lcEnvelopeNodeName + "/" + lcBodyNodeName + "').firstChild.xml", loReturn)
				EndIf
				
				If This.IsOk
					*-- Check Errors
					lcFirstChildBaseName = loBody.firstChild.baseName
					lcFirstChildPrefix = loBody.firstChild.prefix
					If lcFirstChildBaseName == "Fault"
						lcErrorSOAP = This.Err.Eval("lvP1.selectSingleNode('//faultstring').text", loReturn)
						If This.IsOk And Not Empty(lcErrorSOAP)
							This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
						Else
							This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
						EndIf
					Else
						If "ReturnCode" $ lcReturn
							If Empty(lcFirstChildPrefix)
								lcErrorCodeSOAP = This.Err.Eval("lvP1.selectSingleNode('//ReturnCode').text", loReturn)
							Else
								lcErrorCodeSOAP = This.Err.Eval("lvP1.selectSingleNode('//" + lcFirstChildPrefix + ":ReturnCode').text", loReturn)
							EndIf
							If This.IsOk
								If lcErrorCodeSOAP != "0"
									If Empty(lcFirstChildPrefix)
										loNode = loReturn.selectSingleNode("//ReturnMessage")
									Else
										loNode = loReturn.selectSingleNode("//" + lcFirstChildPrefix + ":ReturnMessage")
									EndIf
									If IsNull(loNode)
										If Empty(lcFirstChildPrefix)
											loNode = loReturn.selectSingleNode("//Message")
										Else
											loNode = loReturn.selectSingleNode("//" + lcFirstChildPrefix + ":Message")
										EndIf
										If IsNull(loNode)
											This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
										Else
											lcErrorSOAP = loNode.text
											This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
										EndIf
									Else
										lcErrorSOAP = loNode.text
										This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
									EndIf
								EndIf
							EndIf
						EndIf
					EndIf
				Else
					This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
				EndIf
			Else
				This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
			EndIf
		EndIf
		
		loNode = Null
		loReturn = Null
		loHTTP = Null
    	
		Return Iif(This.IsOk, lcReturn, Null)
	EndFunc

*===================================================================
FUNCTION i_ValidarNroCarpeta(lcNroCarpeta)
*!* Creado: M.Yoo - 28/04/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
	LOCAL lcResult
	
	lcResult = This.ProcEjecutarRet("ValidarNroCarpeta",lcNroCarpeta)
	
	IF ISNULL(lcResult) OR EMPTY(lcResult)
		This.Err.SetNew(-1,"Error al validar carpeta")
	ENDIF
	
	RETURN IIF(This.IsOk,lcResult,null)

ENDFUNC 
*===================================================================
FUNCTION ListarFactDetalle(lnIdTipoComp,lnIdb,lnIdFact)
*!* Creado: M.Yoo - 02/11/2021 - Trello 1961: Solo validar cantidades de arts. modificados
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
	This.Res.ReqFormats = 'TS.ATT'
	IF This.ProcListar("ListarDetalle",lnIdTipoComp,lnIdb,lnIdFact)
		RETURN This.Res.save()
	ENDIF
	
	RETURN null

ENDFUNC 

Enddefine


**************************************************************************************
Define Class FACComprobaTerArti As cwrapper OlePublic
**************************************************************************************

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
	Function leercompleto(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdFact)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_LeerCompleto(lnIdTipoComp,lnIdb,lnIdFact);
		))
ENDFUNC
*===================================================================
*===================================================================
	Function Insertar(lcxmlerr,lcterminal,lcReqFormats,lcXml,lcPais,lcTipo,LcNroCliente, lcNroSucursal, lcTransf, lcXMLRemito)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_insertar(lcXml,lcPais,lcTipo,LcNroCliente, lcNroSucursal, lcTransf, lcXMLRemito);
		))
	ENDFUNC
*===================================================================
*===================================================================
	FUNCTION PrepararValorizacion(lcxmlerr,lcterminal,lcReqFormats,lcXmlArticulos)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_prepararvalorizacion(lcXmlArticulos);
		))
	ENDFUNC
*===================================================================
*===================================================================
	FUNCTION ListarIdbs(lcxmlerr,lcterminal,lcReqFormats, lnIdb, lcOrigen, lcEstado)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ListarIdbs(lnIdb, lcOrigen, lcEstado);
		))
	ENDFUNC
*===================================================================
*===================================================================
	FUNCTION PrepararTelegrama(lcxmlerr,lcterminal,lcReqFormats, lcXmlTelegrama, Interfaz, Tracking_ID)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_PrepararTelegrama(lcXmlTelegrama, Interfaz, Tracking_ID);
		))
	ENDFUNC
*===================================================================
*===================================================================
	FUNCTION GrabarOC(lcxmlerr,lcterminal,lcReqFormats, lcXmlOC, Interfaz, Tracking_ID)
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_GrabarOC(lcXmlOC, Interfaz, Tracking_ID);
		))
	ENDFUNC
*===================================================================
	FUNCTION InsertarFactExportacion(lcxmlerr,lcterminal,lcReqFormats,lcXml,lcPais,lcTipo,LcNroCliente, lcNroSucursal, lcTransf)
*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_InsertarFactExportacion(lcXml,lcPais,lcTipo,LcNroCliente, lcNroSucursal, lcTransf);
		))
	ENDFUNC
*====================================================================
Function ModificarFactTercExport(lcxmlerr,lcterminal,lcReqFormats,lcxml)
*!* Creado: M.Yoo - 10/02/2021 - Trello 1608: Factura para Exportación
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Return This.retornarresultado( @lcxmlerr, ;
		Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
		This.bizent.i_ModificarFactTercExport(lcxml);
		))
	ENDFUNC
*====================================================================
Function PublicarSIDOM(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdMov,lcBloqueo)
	*!* Creado: M.Yoo - 24/03/2021 - Trello 1608: Factura para Exportación
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_PublicarSIDOM(lnIdTipoComp,lnIdb,lnIdMov,lcBloqueo);
			))
ENDFUNC
*====================================================================
Function ValidarNroCarpeta(lcxmlerr,lcterminal,lcReqFormats,lcNroCarpeta)
	*!* Creado: M.Yoo - 24/03/2021 - Trello 1608: Factura para Exportación
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ValidarNroCarpeta(lcNroCarpeta);
			))
ENDFUNC

Enddefine

