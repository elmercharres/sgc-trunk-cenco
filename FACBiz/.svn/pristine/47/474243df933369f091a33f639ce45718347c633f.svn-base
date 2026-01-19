#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.H"
#Include "GeneralBiz\Libs\Valoriza.H"

**************************************************************************************
Define Class BizValorizaft As cBizValorizaMovimiento
	*//* Clase valorizacion de Facturas a Terceros.
	**********************************************************************************

	Protected VMP  && marca valoriza menor precio
	VMP = .F.
	
	Protected EsComodato
	EsComodato   = .F.

	Protected idMoneda
	idMoneda = 0
	Protected MonBase
	MonBase = 0
	Protected MonValor
	MonValor = 1
	Protected FechaServer
	FechaServer = Ctod("")


	*===================================================================
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones subclass
	*
	*===================================================================
	Function CopiarRsVacios(lcRsConceptosFijos, lcRsConceptosVariables)
	*===================================================================
		*-- Se lo asignamos aca porque esta es la clase que conoce la
		*-- estructura de la entidad llamadora.
		&&DoDefault( "ComproTerTotalFijo", "ComproTerTotalVar")
		DoDefault( "ComproTerArtiFijo", "ComproTerArtiVar")
	ENDFUNC
	*===================================================================


	*------------------------------------------------------------------------------
	* Se llama antes de VALORIZAR(), recibe todos los parametros de valorizar mas
	* los XML's de Proveedores y Monedas.
	* Subir los XML's al res y llamar a valorizar.
	*------------------------------------------------------------------------------
	Function PreValorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula, lcXmlProvIdP, lcXmlMoneda, lcxmlartiPV, lctagxmlartiPV)
		If Not Empty( lcXmlProvIdP ) And Not Empty( lcXmlMoneda )
			This.XmlToRes( lcXmlProvIdP )
			This.XmlToRes( lcXmlMoneda )
			this.XmlToRes( lcXmlArtiPV )
		Else
			This.Res.SetNew(1250, "Formato erroneo en XML Proveedor/Moneda" )
		Endif

		This.Valorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula)

		RETURN IIF(This.IsOk, This.Res.save(), NULL)
	Endfunc
	*------------------------------------------------------------------------------

	Function Valorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula)
	*/* Valorización de transacciónes. 

		This.idPais        = lnIdPais
		This.IdEmpresa 	   = lnIdEmpresa
		This.IdRegion      = lnIdRegion

		This.XmlScanUxb    = lcXmlScanUxb
		This.TagXmlScanUxb = lcTagXmlScanUxb

		This.XmlId         = lcXmlIdArti
		This.TagXmlId      = lcTagXmlIdArti

		This.ResVar        = This.Global.GetResource()

		If Not(llNoCalcula)
			This.Validar()			
			If This.IsOk
				This.CopiarRSVacios("ComproTerArtiFijo", "ComproTerArtiVar")
			EndIf
		EndIf

		If This.IsOk
			This.CrearEntidadValoriza()
		EndIf

		If This.IsOk
			This.TraerInfoxValorizar()
		EndIf

		If This.IsOk
			This.Calcular()
		EndIf
		
		If Used("AcumuladoresxSS")
			USE in AcumuladoresxSS
		EndIf
		
		If Vartype(This.oValoriza) = 'O'
			This.oValoriza.SetResInfo(Null)
		EndIf
		
		This.oValoriza = Null
		This.ResVar    = Null
		This.ResOC     = Null
		This.ResON     = Null
		This.ResMNA    = Null
		This.ResWRK    = Null		
		RETURN This.IsOk
	EndFunc

	*------------------------------------------------------------------------------
	* Recupera la información necesaria para valorizar.
	*------------------------------------------------------------------------------
	Function TraerInfoxValorizar()
		Local lnIdProveedor, loRs, lnIdOc, ldFechaImputacion, lnIdTipoCompDet
		Local lnIdEmpresa, lnIdb
		Local loRs As ADODB.RecordSet,;
			loRsCC As ADODB.RecordSet

		Local lnIdCliente, lnIdorden
		
		If Empty( This.FechaServer )
			This.FechaServer = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		Endif

		
		* 1: Traigo el IdOrden del Pais
		This.ListarIdOrdenPais()
		
		
		*-- Saco datos de la cabecera
		lnIdOc = 0
		If This.IsOk
			lnIdCliente = 0
			loRs = This.Res.GetRs(0)
			If loRs.RecordCount > 0
				loRs.MoveFirst()
				lnIdCliente       		= loRs.Fields("IdCliente").Value
				ldFechaImputacion 		= loRs.Fields("FhGeneracion").Value
				lnIdTipoCompDet   		= loRs.Fields("idtipocompdet").Value
				lnIdEmpresa       		= loRs.Fields("IdEmpresa").Value
				lnIdb       	  		= loRs.Fields("Idb").Value
				This.FhImputacionCble 	= lors.Fields("fhimpcontable").value 
			Endif
		Endif

		If This.IsOk
			This.TraerImpEmpresa(lnIdEmpresa)
		ENDIF
		
		* 2: Recuperar los datos impositivos de los articulos.
		If This.IsOk
			This.TraerArtiImpuestosCliente(lnIdCliente,"N")
		Endif

		* 3: Traer otros atributos de los articulos. (IMPORTADO etc..)
		If This.IsOk
			This.TraerAtribArti()
		Endif

		* 5: Traer los datos de la OC ( articulos y descuentos )
		* En el caso de la Fac. Terceros no hay OC's pero se llama igual para que se llene la proiedad This.ResOC
*!*			If This.IsOk
*!*				* Metodo de "BizValorizaMovimiento"
*!*				This.TraerDatosOC(lnIdOc)
*!*			Endif

		* 6: Asignar los valores de la moneda.
		If This.IsOk
			With This.Res.GetRs("Monedas")
				This.idMoneda = .Fields('idmoneda').Value
			Endwith
			This.LeerMoneda(This.idMoneda,This.FechaServer)
			If This.IsOk
				With This.ResVar.GetRs("Valoracion")
					If .RecordCount = 0
						This.err.SetNew(,"No se encontró ninguna Moneda")
					Else
						This.MonBase = (.Fields("Monedabase").Value = 'S')
						** uso valorconv
						If Not This.MonBase
							This.MonValor = .Fields("ValorConv").Value
						Endif
					Endif
				Endwith
			Endif
		ENDIF

		If This.IsOk
			* Trae los datos de la COTizacion ( articulos y descuentos )
			This.TraerDatosMNA()
		Endif

		* 9: Trae los datos del CC
		This.InvocarOtraAPP( This.ResVar, 'MNL', 'CC', 'LeerxIdb', lnIdb)
		loRsCC = This.ResVar.GetRs("CC")

		* 10: Trae las tasas de abasto según corresponda
		* Aclaración: Como los locales no van a poder facturar artículos a terceros
		* 			  nunca traera las tasas de abasto ya que el IdTipo = S es locales
		If This.IsOk
			If loRsCC.Fields("idTipo").Value == "S" And This.IdPais = "ARG"
				Local lnIdOrden
				lnIdOrden = This.LeerIdOrdenMunxIdb(lnIdb)
*!*				lnIdOrden = This.LeerxIdb(lnIdb)
				If This.IsOk
					*** Tasas de Abasto
					This.TraerArtiTasas(lnIdOrden)
				Endif
			Endif
		Endif
		loRsCC = Null
		*------------------------------------------------------------------------------
	Endfunc


	*===================================================================
	*= Functiones para valorizacion de facturas a terceros
	*===================================================================
	Protected Function TraerArtiImpuestosCliente(lnIdCliente,lcTipoImpuesto)
		*===================================================================
		*/* Recuperar los datos impositivos de los articulos.
		*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraAPP( This.ResVar, 'MNA', 'ArtiImpuestos', 'TraerImpXXML', This.idOrden, This.XmlId, This.TagXmlId, lnIdCliente, This.IdEmpresa, lcTipoImpuesto)
		Return This.IsOk
	Endfunc

	*===================================================================
	Protected Function TraerProvImpuestos( lnIdCliente, ldFechaImputacion, lcTipoImpuesto)
		*===================================================================
		*/* Traer datos impositivos del proveedor.
		*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraAPP( This.ResVar, 'MNP', 'ProvDivImp', 'TraerImpuestos', This.idOrden, lnIdCliente, This.IdEmpresa, lcTipoImpuesto, ldFechaImputacion)
		Return This.IsOk
	Endfunc


	*===================================================================
	Function Calcular()
		*===================================================================
*!*			Local lnCostoFacSImpAcum, lnCostoFacSImpCerveza
*!*	 		*Los siguientes cursores se arman para "CalcularImpuestosxProv"
*!*			Create Cursor Acumuladores(Clave C(20), Valor N(19,2))

*!*			Insert Into Acumuladores Values ('cFact', 0.00)
*!*			Insert Into Acumuladores Values ('cFactSimp', 0.00)
*!*			Insert Into Acumuladores Values ('cFactSimpCerveza', 0.00)
*!*			Insert Into Acumuladores Values ('impuestos', 0.00)
*!*			Insert Into Acumuladores Values ('totalRec', 0.00)

*!*			Create Cursor AcumuladoresxSs(SS C(2), CPrecio N(19,2))

		This.CalcularConceptosxArti()
		*-- No se necesita, porque termina eliminando lo que hay en conceptos variables
		* This.CalcularConceptosxTotal()
		* Pablo / Comentado por que no hay que hacerlo, *VERIFICAR*
		* This.GuardarValorConv('RecepProv')

*		Return IIF(This.IsOk, This.Res.Save(), NULL)
	Endfunc

*===================================================================
	Function CalcularConceptosxArti()
	*/* Calculo todos los conceptos fijos y variables.	
		
		Local lndtosPorcP , lndtosMontoP , lndtosPorcF , lndtosMontoF , lndtosPorcN , lndtosMontoN , lcaux
		Local llTENGOMNA
		Local lnCPMenor , lnCPON , lnCPMNA
		Local lnElMenor 	&& 		** NOTAS : 1 = OC , 2 = ON , 3 = MNA
		Local loResMenor
		Local loRsFijo && as ADODB.Recordset
		Local loRsVar  as ADODB.Recordset 
		Local LNID,LCSCA,LNUXB,LORESWRK
		
		Local lnCFSI

		Local loRsARTIMNA , loRsDESCMNA
		
		Local LORSPV, LORESAUX
		
		loRsFijo   = This.ResVar.GetRs('rsConceptosFijos')
		loRsVar    = This.ResVar.GetRs('rsConceptosVariables')
		loRsPV	   = This.Res.GetRs('ArtiPV')
		
		loRsARTIMNA = This.ResMNA.GetRs(0)
		loRsDESCMNA = This.ResMNA.GetRs(1)

		llTENGOMNA  = (loRsARTIMNA.RecordCount > 0)

		DO While !loRsARTIMNA.Eof
*!*				If !This.MonBase		
*!*					This.oValoriza.ConvertirAMonedaBase(This.Resoc , This.MonValor)
*!*				EndIf
			Local lnaImpInt, lnaIvaVenta, llExento, llimportado, lnPV
			
			lnid  = loRsARTIMNA.Fields('id').Value
			lcsca = loRsARTIMNA.Fields('scanning').Value
			lnuxb = loRsARTIMNA.Fields('uxb').Value
			
			loRsPV.Filter = 'Id = ' + Transform(lnid)
			lnPV = loRsPV.Fields('PrecioVenta').Value && Precio de Venta definido por el usuario
			
			This.ObtenerImpuestos( @lnaImpInt, @lnaIvaVenta, @llExento, lnid)

			llimportado = This.oValoriza.ObtenerImportado(lnId)

			This.EsComodato = (This.oValoriza.EsComodato(lnid) = 'S')

			loRsFijo.AddNew()
			loRsFijo.Fields('id').Value       	 		= lnid
			loRsFijo.Fields('scanning').Value 	 		= lcsca
			loRsFijo.Fields('uxb').Value      	 		= lnuxb
			loRsFijo.Fields('PrecioVentaimp').value 	= lnPV 		&& Precio de Venta definido por el usuario. Los impuestos 
			loRsFijo.Fields('PrecioVentaimpbase').value = lnPV	&& se calculan tomando como base este valor.
			

			This.CalcularCostoBruto(loRsFijo)

			loResWRK = This.ResMNA
			
			This.CalcularOtrosGastos(loRsFijo, loResWRK)
			This.CalcularRecargo	(loRsFijo, loResWRK)
			This.CalcularRecargoFin (loRsFijo, loResWRK)

			lnCPMNA = loRsARTIMNA.Fields('cPrecio').Value


			***********************
			** CALCULO DE COSTOS **
			***********************
			*/*copio lo que ya tengo...
			loRsFijo.Fields('cprecioimpbase').Value = lnCPMNA
			loRsFijo.Fields('cprecioimp').Value 	= lnCPMNA
			loRsFijo.Fields('cFact').Value   		= loRsARTIMNA.Fields('cFact').Value
			loRsFijo.Fields('cFactimp').Value   	= loRsARTIMNA.Fields('cFact').Value
			loRsFijo.Fields('cFactimpbase').Value   = loRsARTIMNA.Fields('cFact').Value
			loRsFijo.Fields('cNeto').Value   		= loRsARTIMNA.Fields('cNeto').Value

			* Descuentos al Costo Precio
			This.CalcularDescuentos( loResWRK, 'T', 'P', @lndtosporcP, @lndtosmontoP)
			
			* Costo Precio sin Impuestos
			This.CalcularCostoPrecioSimp(loRsFijo, lndtosporcP, lndtosmontoP)
			
			* Descuentos al Costo Facturado
			This.CalcularDescuentos( loResWRK, 'T', 'F', @lndtosporcF , @lndtosmontoF)
			
			* Costo Facturado sin Impuestos
			This.oValoriza.CalcularCostoFactSImp(This.ResMNA, lndtosporcF , lndtosmontoF)
				loRsFijo.fields('CfactSImpImp').value = loRsFijo.fields('CFactSImp').value
				loRsFijo.fields('CFactSImpImpBase').value = loRsFijo.fields('CFactSImp').value
						
			* Descuentos al Costo Neto
			This.CalcularDescuentos( loResWRK, 'T', 'N', @lndtosporcN, @lndtosmontoN)

			* Descuento de Caja en Monto
			This.oValoriza.CalcularDtoCaja( loResWRK)

			* Costo Neto sin Impuestos
			This.oValoriza.CalcularCostoNetoSImp(This.ResMNA , lndtosporcN, lndtosmontoN)
				loRsFijo.fields('CNetoImp').value = loRsFijo.fields('CNetoSI').value
				loRsFijo.fields('CNetoImpBase').value = loRsFijo.fields('CNetoSI').value



			**************************
			** CALCULO DE IMPUESTOS **
			**************************
			This.CalcularIVAFac(loRsFijo, loRsFijo.Fields('PrecioVentaimp').Value, lnaIvaVenta)
				loRsFijo.fields('IvaImp').value 	= loRsFijo.fields('IvaFacturado').value
				loRsFijo.fields('IvaImpbase').value = loRsFijo.fields('IvaFacturado').value

			This.CalcularIVAExento(loRsFijo, llExento, loRsFijo.Fields('PrecioVentaimp').Value, lnaIvaVenta)

			This.CalcularImpInt(loRsFijo, llimportado, loRsFijo.Fields('PrecioVentaimp').Value, lnaImpInt)
					
			This.CalcularImpuestosxPais( loResWRK, lnid)
			
			
			
			This.CalcularTotalxArti()

			loRsARTIMNA.MoveNext()
			loRsFijo.Filter = 0
			loRsVar.Filter  = 0
			loRsPV.Filter	= 0

		ENDDO
		
*--------------------------------------------------
*--- INSERTO FIJOS Y VARIABLES EN EL THIS.RES -----
*--------------------------------------------------
		LOCAL lcxmlFijos, lcxmlVariables, lcXmlAux
	
		loRsFijo.updatebatch
		loRsVar.updatebatch
		
		lcxmlFijos = This.ResVar.save('RsConceptosFijos')
		lcxmlVariables = This.ResVar.save('RsConceptosVariables')
		
		*** FIJOS ***
		*!* Preparo un cursor para armar un xml con estructura y así poder cargarlo en el This.Res
		LoResAux = createobject('CRES')
		loResAux.ReqFormats = 'TS.ATT'
		loResAux.DefaultTableType = 'C'
		loResAux.SetTableDef(0, , ,"ArtiValorizaFijos" ,"idint I, id I, scanning C(20), uxb I, ss I, cantidad Y, ";
		+ "totalimpbase Y, cbrutoimpbase Y, cprecioimpbase Y, cfactimpbase Y, cfactsimpimpbase Y, cnetoimpbase Y, ";
		+ "recimpbase Y, recfinimpbase Y, otrosgastosimpbase Y, dtocajaimpbase Y, ivaimpbase Y, precioventaimpbase Y, ivaexentoimpbase Y, ";
		+ "impintimpbase Y, totalimp Y, cbrutoimp Y, cprecioimp Y, cfactimp Y, cfactsimpimp Y, cnetoimp Y, ";
		+ "recimp Y, recfinimp Y, otrosgastosimp Y, dtocajaimp Y, ivaimp Y, precioventaimp Y, ivaexentoimp Y, impintimp Y, cPrecioSI Y, ";
		+ "cNetoSI Y, cfact Y, IvaFacturado Y, CNeto Y, CFactsimp Y, DtoCaja Y, MNAOCON C(1)")
		LoResAux.Load(lcxmlFijos)
		LoResAux = NULL
		
		*** VARIABLES ***
		*!* Preparo un cursor para armar un xml con estructura y así poder cargarlo en el This.Res
		LoResAux = createobject('CRES')
		loResAux.reqFormats = 'TS.ATT'
		loResAux.DefaultTableType = 'C'
		loResAux.SetTableDef(0, , ,"ArtiValorizaVar" ,"id I, scanning C(20), uxb I, idconcepto I, importe Y, importebase Y, ";
		+ "idcuenta I, idmaterializa I, aplicaCtoPrecio C(1), Tipo C(1), Monto Y, Porcentaje Y")
		LoResAux.Load(lcxmlVariables)
		LoResAux = NULL

		*!* Armo un Xml Ds.ado
		LoResAux = CREATEOBJECT('CRES')
		LoResAux.ReqFormats = 'DS.ADO'
		LoResAux.DefaultTableType = 'C'
		LoResAux.AddCursor('ArtiValorizaFijos')
		LoResAux.AddCursor('ArtiValorizaVar')
		lcXmlAux = LoResAux.Save()
		LoResAux = NULL
		USE IN 'ArtiValorizaFijos'
		USE IN 'ArtiValorizaVar'

		this.res.reset()
		this.xmltores(lcXmlAux)

		loRsFijo   	= Null
		loRsVar    	= Null
		loRsARTIMNA = Null
		loRsDESCMNA = Null
		loRsPV		= Null
		
	EndFunc

	*===================================================================
	Function CalcularTotalxArti()
	*===================================================================
		Local lnImportesAcum
		lnImportesAcum = 0
		With This.ResVar.GetRs('RsConceptosVariables')
			*--- Solo tomo los impuestos
			.Filter = "IdConcepto < 100 or IdConcepto >= 2000"
			*-- .MoveFirst()
			Do While Not .Eof
				lnImportesAcum = lnImportesAcum + .Fields("Importe").Value
				.MoveNext()
			Enddo
			.Filter = ''
		Endwith

		With This.ResVar.GetRs('RsConceptosFijos')
			If !.Eof
				.Fields('Totalimp').Value = .Fields('PrecioVentaImp').Value + lnImportesAcum	;
					+ .Fields('ivafacturado').Value + .Fields('impintimp').Value
			Endif
		Endwith
	Endfunc

	*===================================================================
	Function CalcularConceptosxTotal()
		*===================================================================
		*-- Le mando un 0 en Id ya que no calcula por artícluo sino por Total
		*-- lo mismo el .F. en llEsPorArti
		This.CalcularImpuestosxProv( 0, .F., 0)
	Endfunc

	*=======================================================================
	Function CalcularImpuestosxPais(loResWork,lnid)
		*===================================================================
		*/* impuestos especiales. (tasas de abasto)
		Local lnImporte
		
		
*--		LOCAL loRsConceptosvar
		
		Do Case
			Case This.IdPais = 'ARG'
				*/* Tasa de Abasto
				If This.ResVar.IsTable('ArtiImpTasaAbasto')   && nunca traje tasas porque no aplican.
					With This.ResVar.GetRs('ArtiImpTasaAbasto')
						.Filter = 'Id='+ Transform(lnid)
						If !.Eof
							lnImporte = This.oValoriza.CalcularTasaAbasto()
							loRsConceptosvar = This.ResVar.GetRs("RsConceptosVariables")
							*-- idConcepto (le mando un 99 por Tasa de Abasto)
							loRsConceptosvar.AddNew
							loRsConceptosvar.Field ("id").Value	         = lnid
							loRsConceptosvar.Fields("importe").Value	 = lnImporte
							loRsConceptosvar.Fields("importebase").Value = lnImporte
							loRsConceptosvar.Fields("idConcepto").Value	 = 99
						Endif
						.Filter = ''
					Endwith
				Endif

			Case This.IdPais = 'CHI'
				*/* Agregar aquí
			Case This.IdPais = 'PER'
				*/* Agregar aquí
		
		Endcase
	
*--		loRsConceptosvar = Null
		
	Endfunc
	*===================================================================
	



	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones internas
	*
	*===================================================================

	*===================================================================
	Function CalcularCostoBruto(loRs)
	*-------------------------------------------------------------------
		Local lcCampo
		With This.ResMNA.GetRs(0)
			lcCampo = 'cbrutoimpbase'
			loRs.fields(lcCampo).value = .Fields('cbruto').Value
			lcCampo = 'cbrutoimp'
			loRs.fields(lcCampo).value = .Fields('cbruto').Value
		EndWith 
	ENDFUNC
	
	*===================================================================
	Function CalcularRecargo(loRsModificar, loResDatos)
	*-------------------------------------------------------------------
		Local lcCampo 
		With loResDatos.GetRs(0)
			lcCampo = 'recimpbase'
			loRsModificar.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * .Fields('Rec').Value / 100 
			lcCampo = 'recimp'
			loRsModificar.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * .Fields('Rec').Value / 100 
		EndWith
	ENDFUNC
	
	*===================================================================
	Function CalcularRecargoFin(loRsModificar, loResDatos)
	*-------------------------------------------------------------------
		Local lcCampo
		With loResDatos.GetRs(0)
			lcCampo = 'recfinimpbase'
			loRsModificar.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * (1 + .Fields('rec').Value / 100) * (.Fields('RecFin').Value / 100)
			lcCampo = 'recfinimp'
			loRsModificar.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * (1 + .Fields('rec').Value / 100) * (.Fields('RecFin').Value / 100)
		EndWith
	ENDFUNC
	
	*===================================================================
	Function CalcularOtrosGastos(loRsModificar, loResDatos)
	*-------------------------------------------------------------------
		Local lcCampo
		With loResDatos.GetRs(0)
			lcCampo = 'otrosgastosimpbase'
			loRsModificar.Fields(lcCampo).Value = .Fields('otrosgastos').Value
			lcCampo = 'otrosgastosimp'
			loRsModificar.Fields(lcCampo).Value = .Fields('otrosgastos').Value
		EndWith
	ENDFUNC
	
	*===================================================================
	Function CalcularCostoPrecioSimp(loRs, lndtosPp ,lndtosMp)
	*-------------------------------------------------------------------
		
		Local lnCprecio, lnCprecioBase

		With This.ResMNA.GetRs(0)
			lnCprecio     = .Fields('cbruto').Value
			lnCprecioBase = .Fields('cbruto').Value
			lnCprecio     = lnCprecio + loRs.Fields('otrosgastosimp').Value     + loRs.Fields('recimp').Value     + loRs.Fields('recfinimp').Value
			lnCprecioBase = lnCprecio + loRs.Fields('otrosgastosimpbase').Value + loRs.Fields('recimpbase').Value + loRs.Fields('recfinimpbase').Value
			lnCprecio 	  = lnCprecio	  - lndtosPp - lndtosMp
			lnCprecioBase = lnCprecioBase - lndtosPp - lndtosMp
		EndWith

		*-- Calcula el costo precio sin impuestos por diferencia para intercompany
		loRs.Fields('CPrecioSi').Value = lnCprecio 

	ENDFUNC
	
	*===================================================================
	Function CalcularIVAexento( loRsModificar, llExentoIva, lnBaseCalculo, lnaIvaVenta)
	*-------------------------------------------------------------------
		If !llExentoIva
			loRsModificar.Fields('ivaexentoimp').Value 		= 0
			loRsModificar.Fields('ivaexentoimpbase').Value  = 0
		Else
			loRsModificar.Fields('IvaExentoImp').Value		= (lnBaseCalculo * lnaIvaVenta)/(100)
			loRsModificar.Fields('IvaExentoImpBase').Value  = (lnBaseCalculo * lnaIvaVenta)/(100)
		EndIf
	ENDFUNC
	
	*===================================================================
	Function CalcularImpInt(loRsModificar, llimportado, lnBaseCalculo, lnaimpint )
	*-------------------------------------------------------------------
		If llimportado
			loRsModificar.Fields('ImpIntImp').Value 	= 0
			loRsModificar.Fields('ImpIntImpBase').Value = 0
		ELSE
			loRsModificar.Fields('ImpIntImp').Value 	= (lnBaseCalculo * lnaImpInt )/(100)
			loRsModificar.Fields('ImpIntImpBase').Value = (lnBaseCalculo * lnaImpInt )/(100)
		EndIf
	ENDFUNC
	
	*===================================================================
	Function CalcularIVAFac( loRsModificar, lnBaseCalculo, lnaIvaVenta)
	*-------------------------------------------------------------------
		loRsModificar.Fields('IvaFacturado').Value = (lnBaseCalculo * lnaIvaVenta) / 100
	EndFunc
	
	*===================================================================
	Function ObtenerImpuestos(lnaImpInt, lnaIvaVenta, llExento, lnId)
	*-------------------------------------------------------------------
		Local loRsI

		lnaImpInt = 0
		lnaIvaVenta = 0
		llExento = .F.

		loRsI = This.resVar.GetRs('artiimpuestos')
		With loRsI
			.Filter = 'ID=' + Transform(lnId)

			lnaIVAVenta = 0
			.Find('idimptipo = 2') && iva venta
			If !loRsi.Eof
				lnaIvaVenta = .Fields('alicuota').Value
			EndIf

			*-- FRZ - 18-9 - Fernando
			*-- IVA Venta Cons. Final
			.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=1'
			If .Eof
				*-- IVA Venta Otros Conusmidores
				.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=2'
			EndIf
			*-- Fin FRZ - 18-9 - Fernando
			If !.Eof
				If .Fields('alicuota').Value = 0
					llExento = .T.
				EndIf
			EndIf
			.Filter = 'ID=' + Transform(lnId)
			
			lnaImpInt = 0
			.Find('idimptipo = 3') && iimpuesto interno
			If !.Eof
				lnaImpInt = .Fields('alicuota').Value
			EndIf
			.Filter = ''
		EndWith
		loRsI = Null
	EndFunc

	*===================================================================
	Function CalcularDescuentos(loRes, lcDtosCalcula, lcTipoDto, lndtosporc, lndtosmonto)
		Local loRs, lcaux, loRsRecargos, loRsFijo
		Local lnId, lcScanning, lnUxB
		Local LNDTOSPORCN, LNDTOSPORCF, LNDTOSPORCP, LNDESCCALC, LORSCOSTOS, LNIDAPLICA, LNIMPORTE, LORSFIJOAUX
		
		lndtosporCN = 1
		lndtosporCF = 1
		lndtosporCP = 1
		LnDescCalc = 0
		lndtosporc = 0 
		lndtosmonto = 0

 		If Not loRes.IsTable(1)	&& por las dudas que no haya descuentos.
	 		*/* si no hay descuentos paso de largo. (oc especiales¿?) devuelvo 1 y 0
	 		Return .T.
	 	EndIf 
	 	
		With loRes.GetRs(0)
			lnId 	   = .Fields("id").Value
			lcScanning = .Fields("scanning").Value
			lnUxB	   = .Fields("UxB").Value
		EndWith

		loRsCostos = loRes.GetRs(0)
		With loRes.GetRs(1)
			DO Case 
				Case lcTipoDto = 'P'  && Descuento del Costo Precio.
				
					lnIdAplica  = APLICACP
					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcScanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			lcaux   =  lcaux + " and afectactoprecio='S'"
		 			.Filter = lcaux

					DO while Not .Eof
						If (.Fields("Tipo").Value = "P")
							lnImporte 	= (loRsCostos.Fields('cbruto').Value + loRsCostos.Fields('otrosgastos').Value ) * (1 + loRsCostos.Fields('rec').Value / 100) * (1 + loRsCostos.Fields('recfin').Value / 100) * (lndtosporCP)  * (.Fields("porcentaje").Value / 100)
							lndtosporCP = lndtosporCP * (1 -  .Fields("porcentaje").Value / 100)
							lndtosporc 	= lndtosporc + lnImporte
						Else
							lnImporte 	= .Fields("monto").Value 
							lndtosmonto = lndtosmonto + lnImporte
						EndIf
						.MoveNext()
					EndDo
			
				Case lcTipoDto = 'F'  && Descuento del Costo Facturado.
					loRsFijoAux = This.ResVar.GetRs('rsConceptosFijos')

					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			loRsFijoAux.Filter = lcaux

					.Filter =  ''
			 		lnIdAplica  = APLICACF
					lcaux   =  "id=" + Transform(lnid)
					lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
					lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
					lcaux   =  lcaux + " and idmaterializa=1"
					lcaux   =  lcaux + " and afectactoprecio='N'"
	 				.Filter = lcaux
	 				DO while Not .Eof
						If (.Fields("Tipo").Value = "P")
							lnImporte 	= loRsFijoAux.Fields('cPrecioSI').Value * .Fields("porcentaje").Value / 100
							lndtosporc 	= lndtosporc + lnImporte
						Else
							lnImporte 	= .Fields("monto").Value
							lndtosmonto = lndtosmonto + lnImporte
						EndIf
						.MoveNext()
					EndDo

				Case lcTipoDto = 'N'  && Descuento del Costo Neto.
					loRsFijoAux = This.ResVar.GetRs('rsConceptosFijos')

					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			loRsFijoAux.Filter = lcaux

				 	.Filter = ''
				 	lnIdAplica  = APLICACN
					lcaux   =  "id=" + Transform(lnid)
	 				lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
	 				lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
	 				lcaux   =  lcaux + " and idmaterializa>=2 and idmaterializa<=4"
	 				lcaux   =  lcaux + " and afectactoprecio='N'"
	 				.Filter = lcaux
	 				DO while Not .Eof

						If (.Fields("Tipo").Value = "P")
							LnDescCalc = loRsFijoAux.Fields('cFactSImp').Value * .Fields("porcentaje").Value / 100
							lndtosporc = lndtosporc + LnDescCalc 
						Else
							LnDescCalc 	= .Fields("monto").Value
							lndtosmonto = lndtosmonto + LnDescCalc 
						EndIf

						.MoveNext()
					EndDo
			EndCase
		EndWith
		loRsCostos 	= Null
		loRsFijoAux = Null
		loRS 		= Null
	EndFunc
	


Enddefine
