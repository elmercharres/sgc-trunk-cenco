#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"


**************************************************************************************
define class bizFacProvS as bizFacProv
**************************************************************************************

	NomEntidad  = "FACProvS"

	*===================================================================
	function i_actualizar(lnidb, lnidmovp, lnidbaj, lnidmovaj, lcts, lcpais)
		*===================================================================
		* Agregado al Estandar Por Juan Pablo Rodriguez
		local lcnumero, lcxmlpartes, lnmoneda, lnvalorconv, lcesmonedabase
		local lnidempresa, lnidregion, lcesfaena, lcentidadsgl
		* Fin Agregado
		this.prepararsubent()

		if this.isok
			this.i_leercompletopartes(lnidb, lnidmovp)
		endif

		* Agregado al Estandar Por Juan Pablo Rodriguez
		if this.isok
			with this.res.getrs(this.nomtabla)
				if .recordcount > 0
					lnidempresa = .fields("IdEmpresa").value
					lnidregion	= .fields("IdRegion").value
					lcesfaena	= .fields("EsFaena").value
				endif
			endwith
		endif
		* Fin Agregado

		* Agregado al Estandar Por Juan Pablo Rodriguez
		if this.isok
			this.traermonedas(@lnmoneda, @lnvalorconv, @lcesmonedabase )
		endif

		if this.isok
			with this.subent[1]
				lcxmlpartes = .generarxmlpartes("Partes")
				if not .isok
					this.err.setfrom(.err)
				endif
			endwith
		endif

		if this.isok
			lcentidadsgl = iif(lcesfaena = "S", "RecepFaena", "RecepProv")
			this.invocarotraapp( this.res, "SGL", lcentidadsgl, "TraerValorizacionxFac", lcxmlpartes, "Partes", lcesmonedabase, lnidempresa, lnidregion)
			if this.isok
				this.subent[2].eliminarcantidadcero()
			endif
		endif

		if this.isok
			with this.subent[3] && Totales del Proveedor
				if this.isok
					if not .leern(this.idtipocomp, lnidb, lnidmovp)
						this.err.setfrom( .err, .err.value )
					endif
				endif
			endwith
		endif

		* Fin Agregado

		if this.isok
			this.generarcursorimpuestos( lcpais )
		endif

		*-- valida
		if this.isok
			* Modificado al Estandar Por Juan Pablo Rodriguez
			*		This.Validar(beTipoValInse)
			this.validar(betipovalmodi, lcpais)
			* Fin Modificado
		endif

		*-- prepara para guardar (insercion en temp.)
		if this.isok
			this.prepguardar( betipovalinse)
		endif
		* Fin Agregado

		*-- si corresponde genera mensaje para BizTalk del evento actual
		if this.isok and this.autogenerarmsgbts
			this.generarmsgbtsfromtables( lcxml, "Upsert", "I")
		endif
		*-- Solo si esta grabando en tablas temporales ...
		if this.isok and this.usamanliba
			*-- Prepara para grabar en tablas temporales ...
			this.prepguardarman(betipovalinse)

			if this.isok
				with this.subent[2]
					.insertartmpsubent(this.idtipocomp, lnidb, lnidmovp)
					if not .isok
						this.err.setfrom( .err, .err.value)
					endif
				endwith
			endif
		endif

		if this.isok
			this.invocart("t_Actualizar", lnidb, lnidmovp, lnidbaj, lnidmovaj, lcts, this.idtemp)
		endif

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		if this.usamanliba
			this.eliminartmp()
		endif

		if used("Impuestos")
			use in impuestos
		endif

		lcxmlpartes = null

		* Modificado al Estandar Por Juan Pablo Rodriguez
		return iif(this.isok, '', null)
		* Fin Modificado
	endfunc

	*===================================================================
	function t_actualizar(lnidb, lnidmovp, lnidbaj, lnidmovaj, lcts, lnidtemp)
		*===================================================================
		if this.isok
			this.cambiarestadopendienteconfirmacion(lnidb, lnidmovp, lcts)
		endif
		if this.isok
			with this.crearnuevaent("FACAjuste")
				if .isok
					.idtemp = this.idtemp
				endif
				if .isok
					if not .eliminarvalorizacion(lnidbaj, lnidmovaj)
						this.err.setfrom(.err, .err.value)
					endif
				endif
				if .isok
					if not .rechazarpendientes(lnidbaj, lnidmovaj)
						this.err.setfrom(.err, .err.value)
					endif
				endif
			endwith
		endif
		if this.isok
			this.actualizarreal(lnidb, lnidmovp)
		endif
		return iif(this.isok,'',null)
	endfunc

	*===================================================================
	function i_insertar(lcxml, lcpais)
		*===================================================================
		*override
		* Agregado al Estandar Por Juan Pablo Rodriguez
		local lcnumero, lnmoneda, lnvalorconv, lcesmonedabase
		local lnidempresa, lnidregion
		local lnidtempajuste, lcxmlajuste
		local lcxmlctacte, lcxmlasiento, lcxmlpartes
		local lcesfaena, lcentidadsgl
		local lcxmlnd, lcxmlctactend, lcxmlasientond, lnidtempnd
		local lcxmlret , lcresult

		* Fin Agregado
		if this.xmltores( lcxml)
			this.prepararsubent()
		endif

		* Agregado al Estandar Por Juan Pablo Rodriguez
		if this.isok
			this.traermonedas(@lnmoneda, @lnvalorconv, @lcesmonedabase )
		endif

		if this.isok
			with this.res.getrs(this.nomtabla)
				if .recordcount > 0
					lnidempresa = .fields("IdEmpresa").value
					lnidregion	= .fields("IdRegion").value
					lcesfaena	= .fields("EsFaena").value
				endif
			endwith
		endif

		* Con los Partes Asociados por pantalla
		* Hay que generar un xml para enviar a SGL a obtener la valorización de los mismos.
		if this.isok
			with this.subent[1]  && Partes Asociados al Boleto de Pago
				lcxmlpartes = .generarxmlpartes("Partes")
				if not .isok
					this.err.setfrom(.err)
				endif
			endwith
		endif

		* Fin procesar los partes ingresados por pantalla
		* Invocar al servicio de SGL que trae los artículos y la valorización (artículos y totales)
		if this.isok
			lcentidadsgl = iif(lcesfaena = "S", "RecepFaena", "RecepProv")
			this.invocarotraapp( this.res, "SGL", lcentidadsgl, "TraerValorizacionxFac", lcxmlpartes, "Partes", lcesmonedabase, lnidempresa, lnidregion)

			if this.isok
				this.subent[2].eliminarcantidadcero()
			endif
		endif
		* Fin Invocar a SGL


		* Los totales del Proveedor se cargaron por pantalla en Moneda de Compra
		* Hay que calcular el valor en moneda nacional (cotizaabase) y
		if this.isok
			With this.subent[3] && Totales del Proveedor
				if this.isok
					if not .cotizarabase(lnvalorconv)
						this.err.setfrom( .err, .err.value )
					endif
				endif
				if this.isok
					if not .calculartotal()
						this.err.setfrom( .err, .err.value )
					endif
				endif
			EndWith
		Endif
		* Fin de procesar los totales del proveedor

		*-- valida
		if this.isok
			this.generarcursorimpuestos( lcpais )
		endif
		* Fin Agregado

		* Modificado al Estandar Por Juan Pablo Rodriguez
		if this.isok
			*		This.Validar(beTipoValInse)
			this.validar(betipovalinse, lcpais)
			* Fin Modificado
		endif

		*-- Para recuperar el IdInterno ...
		if this.isok and !empty(this.campoidinterno)
			this.obtieneyreemplazaidinterno()
		endif

		*-- Se cargan las Retenciones de la Factura
		If This.IsOk
			With this.subent[3]
				If Not .CargarRetencionesFac() && Retenciones de la Factura
					this.err.setfrom( .err, .err.value )
				EndIf
			EndWith		
		EndIf	

		* Agregado al Estandar Por Juan Pablo Rodriguez
		if this.isok and this.estado = estado_bp_correctoajuste
			lcxmlajuste = this.prepararajusteautomatico(this.idb, this.idinterno, lnmoneda, lnvalorconv, @lnidtempajuste)
		endif

		if this.isok
			if (this.estado == estado_bp_correcto) or (this.estado == estado_bp_correctoajuste)
				this.bpcorrectopreparar(this.idb, this.idinterno,;
					@lnidtempnd, @lcxmlnd, @lcxmlctactend, @lcxmlasientond, ;
					@lcxmlctacte, @lcxmlasiento, .f.)
			endif
		endif
		* Fin Agregado

		*-- prepara para guardar (insercion en temp.)
		if this.isok
			this.prepguardar( betipovalinse)
		endif

		*-- si corresponde genera mensaje para BizTalk del evento actual
		if this.isok and this.autogenerarmsgbts
			this.generarmsgbtsfromtables( lcxml, "Upsert", "I")
		endif
		*-- Solo si esta grabando en tablas temporales ...
		if this.isok and this.usamanliba
			*-- Prepara para grabar en tablas temporales ...
			this.prepguardarman(betipovalinse)

			*-- Llamo al insertar de detalles en Manliba ...
			if this.isok
				this.insertartmp()
			endif
		endif

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		if this.isok and !empty(this.campoidinterno)
			this.res.reqformats     = 'DS.ADO'
			this.res.reqformatsupda = 'UP.ADO'
			* Modificado al Estandar Por Juan Pablo Rodriguez
			*			lcXml = This.Res.Save(This.NomEntidad, "*")
			lcxml = this.res.save(this.nomentidad)
			* Fin Modificado
		endif

		*-- invoca al componente transaccional y retorna
		if this.isok
			* Modificado al Estandar Por Juan Pablo Rodriguez
			*			lcResult = This.InvocarT("t_Insertar", lcXml)
			lcresult = this.invocart("t_Insertar", lcxml, this.estado, ;
				lnidtempajuste, lcxmlajuste, ;
				lnidtempnd, lcxmlnd, lcxmlctactend, lcxmlasientond,;
				lcxmlctacte, lcxmlasiento, lcxmlpartes)
			* Fin Modificado
		endif
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		if this.usamanliba
			this.eliminartmp()
		endif

		* Agregado al Estandar Por Juan Pablo Rodriguez
		if this.usamanliba
			if not empty(lnidtempajuste)
				this.eliminartmpajusteautomatico(lnidtempajuste)
			endif

			if this.isok
				if not empty(lnidtempnd)
					this.bpcorrectoeliminartmp(lnidtempnd)
				Endif  
			endif
		endif
		* Fin Agregado

		if this.isok
			if (this.estado == estado_bp_correcto) or (this.estado == estado_bp_correctoajuste)
				lcxmlret = this.insertarennotas(lcresult, tipocomp_boletopago, this.idb, this.idinterno, this.estado)
			else
				lcxmlret = this.insertarennotasvacio(tipocomp_boletopago, this.idb, this.idinterno, this.estado)
			endif
		endif

		if used("CurAjuste")
			use in curajuste
		endif

		if used("Impuestos")
			use in impuestos
		endif

		lcxmlnd			= null
		lcxmlctacte 	= null
		lcxmlasiento 	= null
		lcxmlpartes 	= null
		lcxmlajuste		= null
		* Fin Agregado

		* Modificado al Estandar Por Juan Pablo Rodriguez
		return iif(this.isok, lcxmlret, null)
		* Fin Modificado
	endfunc

	*===================================================================
	function t_insertar(lcxml, lcestadobp, ;
			lnidtempajuste, lcxmlajuste, ;
			lnidtempnd, lcxmlnd, lcxmlctactend, lcxmlasientond,;
			lcxmlctacte, lcxmlasiento, lcxmlpartes)
		*===================================================================
		local lcxmlret
		local lcret , lctagpartes

		lcxmlret = ''
	
		if this.isok
			lcret = dodefault(lcxml)
		endif

		if this.isok
			if (lcestadobp == estado_bp_correctoajuste)
				this.actualizarajusteautomatico(lcxmlajuste, lnidtempajuste)
			endif
		endif

		if this.isok
			if (lcestadobp == estado_bp_correcto) or (lcestadobp == estado_bp_correctoajuste)
				lcxmlret = this.bpcorrectoactualizar(lnidtempnd, lcxmlnd, lcxmlctactend, lcxmlasientond,;
					lcxmlctacte, lcxmlasiento)
			endif
		endif

		if this.isok
			** Cambiar el Estado en SGL
			lctagpartes = "Partes"
			this.invocarotraapp( , "SGL", "Recepcion", "AsignarEstadoFac", lcxmlpartes, lctagpartes)
		endif

		return iif(this.isok, lcxmlret, null)
	endfunc
	*===================================================================


	*=================================================================
	function prepararajusteautomatico(lnidb, lnidmov, lnmoneda, lnvalorconv, lnidtemp)
		*=================================================================
		local lcxml

		with this.crearnuevaent("FACAjuste", this.res)
			if .isok
				lcxml = .prepararajusteautomatico(this.idb, this.idinterno, lnmoneda, lnvalorconv)
				*--Seba Event - Long
				if not .isok
					this.err.setfrom(.err,.err.value)
				endif
					
				lnidtemp = .idtemp
			endif
		
		endwith

		return iif(this.isok, lcxml, null)
	endfunc

	*=================================================================
	function actualizarajusteautomatico(lcxml, lnidtemp)
		*=================================================================
		with this.crearnuevaent("FACAjuste", this.res)
			.actualizarajusteautomatico(lcxml, lnidtemp)
			if not .isok
				this.err.setfrom( .err, .err.value )
			endif
		endwith

		return this.isok
	endfunc

	*=================================================================
	function eliminartmpajusteautomatico(lnidtemp)
		*=================================================================
		with this.crearnuevaent("FACAjuste")
			if not .eliminarmanliba(lnidtemp)
				this.err.setfrom(.err,.err.value)
			endif
		endwith
		return this.isok
	endfunc

	*===================================================================
	function validar( lntipoval, lcpais )
		*===================================================================
		local lors as adodb.recordset
		local lorsempfijo as adodb.recordset, lorsempvar as adodb.recordset
		local lorsprofijo as adodb.recordset, lorsprovar as adodb.recordset
		local lorsempfijoxart as adodb.recordset, lorsempvarxart as adodb.recordset
		local loTotalIvaEmpresa as adodb.recordset, loTotalIvaProveedor as adodb.recordset

		local lnidb, lcestado, lnproimp, lndif, lnidempresa, lnidconcepto
		local lnemptotal, lnemptotalbase, lnempimp, lnempimpbase, lnprototal
		local lnidregion, lnid, lcscanning, lnuxb, lcfilter
		local lnIdImp, llContinua, lnImporte, lnIva
		
		llContinua = .F.

		if (lntipoval = betipovalinse)
			create cursor curajuste(fijovar c(1), idconcepto i, nomcampo c(50), empimporte y, proimporte y)
		endif

		lors 		= this.res.getrs(this.nomtabla)
		lorsempfijo = this.res.getrs("TraerTotalVal")
		lorsprofijo	= this.res.getrs("FACProvTotalProvFijo")
		lorsempvar	= this.res.getrs("TraerTotalValVar")
		lorsprovar	= this.res.getrs("FACProvTotalProvVar")
		loTotalIvaEmpresa = this.res.getrs("TraerTotalIva")
		loTotalIvaProveedor = this.res.getrs("FACprovTotProvIVA")
		
		if this.isok and lorsempfijo.recordcount > 0
			if lorsempfijo.fields("TotalImpBase").value = 0 or isnull(lorsempfijo.fields("TotalImpBase").value) then
				this.err.setnew( 190,'El parte no está valorizado o todos sus artículos son en comodato' )
			endif
		endif

		if this.isok
			lnidempresa	= lors.fields("IdEmpresa").value
			lnidb 		= lors.fields("Idb").value
			lcestado	= lors.fields("Estado").value
			lnidregion	= lors.fields("IdRegion").value
		endif

		if this.isok
			this.generarcursorconceptofijo(lnidb, .f.)
		endif

		if this.isok
			if (lntipoval = betipovalinse)
				this.generarcursorrangosbp(lnidempresa)
			endif
		endif

		
		*--	*!* 11/08/2004 No aplica la Percepcion IIBB BsAs para el artículo que posea la Percepcion IIBB (Cerveza) - Solicitado por Impuestos -
		*--Inicio Seba
		*--Le saco a el Rs el Impuesto y se lo resto a el Total , si corresponde !!!!
				
		if this.isok
		
			lorsempfijoxart = this.res.getrs("TraerxArtVal")
			lorsempvarxart = this.res.getrs("TraerxArtValVar")

			lnempimp = 0
			lnempimpbase = 0

			if lorsempfijoxart.recordcount > 0
				lorsempfijoxart.movefirst
				do while not lorsempfijoxart.eof

					lnid 		= lorsempfijoxart.fields("ID").value
					lcscanning	= lorsempfijoxart.fields("SCANNING").value
					lnuxb		= lorsempfijoxart.fields("UXB").value

					lcfilter = "Id = " + alltrim(str(lnid)) + " And " + ;
						"scanning = '" + lcscanning + "' And " + ;
						"Uxb = " + alltrim(str(lnuxb)) + " And " + ;
						"Importe <> 0 And ImporteBase <> 0 "

					lcfilter = "(" + lcfilter + "And IdConcepto = " + alltrim(str(concepto_percep_iibb_bsas)) + ") Or " + ;
						"(" + lcfilter + "And IdConcepto = " + alltrim(str(concepto_percep_iibb_cerveza)) + ")"

					lorsempvarxart.filter = lcfilter
					if lorsempvarxart.recordcount > 1 && ambos conceptos
						lorsempvarxart.sort = "IdConcepto ASC"
						lorsempvarxart.movefirst
						do while not lorsempvarxart.eof
							if lorsempvarxart.fields("IdConcepto").value = concepto_percep_iibb_bsas
								lnempimp		= lnempimp + lorsempvarxart.fields("Importe").value
								lnempimpbase	= lnempimpbase + lorsempvarxart.fields("ImporteBase").value
								lorsempvarxart.fields("Importe").value = 0
								lorsempvarxart.fields("ImporteBase").value = 0
							endif
							lorsempvarxart.movenext
						enddo
					endif
					lorsempfijoxart.movenext
				enddo
				
				*--Vuelo los Rs 
				
				lorsempvarxart.filter = ""
				lorsempfijoxart.filter = ""

				*!* Recalcular el total del concepto
				lnemptotal		= 0
				lnemptotalbase	= 0
				
				if this.isok and lorsempvar.recordcount > 0 and lnempimp > 0 and lnempimpbase > 0
					lorsempvar.movefirst
					lorsempvar.find("IdConcepto = " + alltrim(str(concepto_percep_iibb_bsas)))
					if not lorsempvar.eof and lorsempvar.fields("Importe").value <> 0 and ;
							lorsempvar.fields("ImporteBase").value <> 0
						lnemptotal		= lorsempvar.fields("Importe").value
						lnemptotalbase	= lorsempvar.fields("ImporteBase").value
						lnemptotal		= lnemptotal - lnempimp
						lnemptotalbase	= lnemptotalbase - lnempimpbase
						if lnemptotal >= 0 and lnemptotalbase >= 0
							lorsempvar.fields("Importe").value = lnemptotal
							lorsempvar.fields("ImporteBase").value = lnemptotalbase
						else
							this.err.setfrom ( ,"Error en el calculo del concepto")
						endif
					endif
				endif
			endif
		endif
		
		
		
		*!* Fin 11/08/2004
		*--FIN
				
		
		if this.isok and lorsempvar.recordcount > 0
			lorsempvar.movefirst
			do while not lorsempvar.eof
				lnidconcepto 	= lorsempvar.fields("IdConcepto").value
				if this.es_impuesto(lnidconcepto)
					* Buscar el Concepto en el RS de la Empresa
					if lorsprovar.recordcount > 0
						lorsprovar.movefirst
						lorsprovar.find("IdConcepto = " + alltrim(str(lnidconcepto)))
						if not lorsprovar.eof
							* Verificar si corresponde o no la percepción.
							if this.noaplicapercep(lnidconcepto , lorsempfijo.fields("CFactSimpImp").value, lorsempvar.fields("Importe").value)
								this.subent[2].eliminarconcepto(lnidconcepto)
							endif
						else
							this.subent[2].eliminarconcepto(lnidconcepto)
						endif
					else
						this.subent[2].eliminarconcepto(lnidconcepto)
					endif
				endif
				lorsempvar.movenext
			enddo
		endif

		* Variable para calcular el total empresa
		if this.isok
			lnemptotal 		= 0
			lnemptotalbase 	= 0
		endif

		* Validar los Conceptos Fijos
		if this.isok
			select conceptofijo
			scan for fijovar = "F" and tipo <> "T" && Recorre los Fijos que no sean el Total
				lnempimp 		= lorsempfijo.fields(alltrim(conceptofijo.nomcampo)).value
				lnempimpbase	= lorsempfijo.fields(alltrim(conceptofijo.nomcampo) + "Base").value
				lnproimp 		= lorsprofijo.fields(alltrim(conceptofijo.nomcampo)).value
				lndif			= abs(lnempimp - lnproimp)
				lnemptotal		= lnemptotal + lnempimp
				lnemptotalbase	= lnemptotalbase + lnempimpbase
				*AAL*-> hacer esto solo si lcEstado <> ESTADO_BP_PENDIENTEAJUSTE
				if (lntipoval = betipovalinse) and (lcestado <> estado_bp_pendienteajuste)
					if lndif > 0
						if this.tolerancia(lnempimp, lndif)
							insert into curajuste values("F", conceptofijo.idconcepto, conceptofijo.nomcampo, lnempimp, lnproimp)
							lcestado = estado_bp_correctoajuste
						else
							lcestado = estado_bp_pendienteajuste
							*AAL*-> Exit
						endif
					endif
				endif
				*AAL*-> Fin hacer esto// Sacar exit del else
			endscan
		endif

		* Validar los Conceptos Variables tomando como referencia los del Proveedor
		if this.isok and lorsprovar.recordcount > 0	&& *AAL*->and lcEstado <> ESTADO_BP_PENDIENTEAJUSTE
			lorsprovar.movefirst
			do while not lorsprovar.eof
				 
				lnidconcepto 	= lorsprovar.fields("IdConcepto").value
				lnproimp		= lorsprovar.fields("Importe").value
				lnempimp		= 0
				lnempimpbase	= 0
				if lorsempvar.recordcount > 0
					* Buscar el Concepto en el RS de la Empresa
					lorsempvar.movefirst
					lorsempvar.find("IdConcepto = " + alltrim(str(lnidconcepto)))
					if not lorsempvar.eof
						lnempimp		= lorsempvar.fields("Importe").value
						lnempimpbase	= lorsempvar.fields("ImporteBase").value
						lnemptotal		= lnemptotal + lnempimp
						lnemptotalbase	= lnemptotalbase + lnempimpbase
					endif
				endif
				*AAL*-> hacer esto solo si lcEstado <> ESTADO_BP_PENDIENTEAJUSTE
				if (lntipoval = betipovalinse) and lcestado <> estado_bp_pendienteajuste
					lndif		= abs(lnempimp - lnproimp)
					if lndif > 0
						if this.tolerancia(lnempimp, lndif)
							insert into curajuste values("V", lnidconcepto, space(0), lnempimp, lnproimp)
							lcestado = estado_bp_correctoajuste
						else
							lcestado = estado_bp_pendienteajuste
							*AAL*-> exit
						endif
					endif
				endif
				*AAL*-> Fin hacer esto// Sacar exit del else
				lorsprovar.movenext
			enddo
		endif

		*!* 11/08/2004 No aplica la Percepcion IIBB BsAs para el artículo que posea la Percepcion IIBB (Cerveza) - Solicitado por Impuestos -
&&			if this.isok
&&				lorsempfijoxart = this.res.getrs("TraerxArtVal")
&&				lorsempvarxart = this.res.getrs("TraerxArtValVar")

&&				lnempimp = 0
&&				lnempimpbase = 0

&&				if lorsempfijoxart.recordcount > 0
&&					lorsempfijoxart.movefirst
&&					do while not lorsempfijoxart.eof

&&						lnid 		= lorsempfijoxart.fields("ID").value
&&						lcscanning	= lorsempfijoxart.fields("SCANNING").value
&&						lnuxb		= lorsempfijoxart.fields("UXB").value

&&						lcfilter = "Id = " + alltrim(str(lnid)) + " And " + ;
&&							"scanning = '" + lcscanning + "' And " + ;
&&							"Uxb = " + alltrim(str(lnuxb)) + " And " + ;
&&							"Importe <> 0 And ImporteBase <> 0 "

&&						lcfilter = "(" + lcfilter + "And IdConcepto = " + alltrim(str(concepto_percep_iibb_bsas)) + ") Or " + ;
&&							"(" + lcfilter + "And IdConcepto = " + alltrim(str(concepto_percep_iibb_cerveza)) + ")"

&&						lorsempvarxart.filter = lcfilter
&&						if lorsempvarxart.recordcount > 1 && ambos conceptos
&&							lorsempvarxart.sort = "IdConcepto ASC"
&&							lorsempvarxart.movefirst
&&							do while not lorsempvarxart.eof
&&								if lorsempvarxart.fields("IdConcepto").value = concepto_percep_iibb_bsas
&&									lnempimp		= lnempimp + lorsempvarxart.fields("Importe").value
&&									lnempimpbase	= lnempimpbase + lorsempvarxart.fields("ImporteBase").value
&&									lorsempvarxart.fields("Importe").value = 0
&&									lorsempvarxart.fields("ImporteBase").value = 0
&&								endif
&&								lorsempvarxart.movenext
&&							enddo
&&						endif
&&						lorsempfijoxart.movenext
&&					enddo
&&					lorsempvarxart.filter = ""
&&					lorsempfijoxart.filter = ""

&&					*!* Recalcular el total del concepto
&&					lnemptotal		= 0
&&					lnemptotalbase	= 0
&&					if this.isok and lorsempvar.recordcount > 0 and lnempimp > 0 and lnempimpbase > 0
&&						lorsempvar.movefirst
&&						lorsempvar.find("IdConcepto = " + alltrim(str(concepto_percep_iibb_bsas)))
&&						if not lorsempvar.eof and lorsempvar.fields("Importe").value <> 0 and ;
&&								lorsempvar.fields("ImporteBase").value <> 0
&&							lnemptotal		= lorsempvar.fields("Importe").value
&&							lnemptotalbase	= lorsempvar.fields("ImporteBase").value
&&							lnemptotal		= lnemptotal - lnempimp
&&							lnemptotalbase	= lnemptotalbase - lnempimpbase
&&							if lnemptotal >= 0 and lnemptotalbase >= 0
&&								lorsempvar.fields("Importe").value = lnemptotal
&&								lorsempvar.fields("ImporteBase").value = lnemptotalbase
&&							else
&&								this.err.setfrom ( ,"Error en el calculo del concepto")
&&							endif
&&						endif
&&					endif
&&				endif
&&			endif
&&			*!* Fin 11/08/2004

		*** subent[2].CalcularTotal
		* Modificación 9/9/2002
		if this.isok
			with this.subent[2]
				if this.isok
					if not .calculartotal()
						this.err.setfrom( .err, .err.value )
					endif
				endif
			endwith
		endif
		* Fin Modificación 9/9/2002

		if this.isok
			* Esta validación es para ver si la diferencia de totales está dentro de la tolerancia
			if (lntipoval = betipovalinse) and (lcestado <> estado_bp_pendienteajuste)
				* En la variable lnEmpTotal tengo el Total de la Empresa
				lnprototal = lorsprofijo.fields("TotalImp").value
				** 				lnEmpTotal = loRsEmpFijo.Fields("TotalImp").Value
				lndif			= abs(lnemptotal - lnprototal)
				if lndif > 0
					if this.tolerancia(lnemptotal, lndif)
						lcestado = estado_bp_correctoajuste
					else
						lcestado = estado_bp_pendienteajuste
					endif
				endif
			endif

			if (lntipoval = betipovalinse)
				this.estado	= lcestado
				if lcestado = estado_bp_correctoajuste
					this.res.addcursor("CurAjuste")
				endif
			else
				this.estado	= estado_bp_pendienteconf
			endif

			lors.fields("Estado").value  				= this.estado
			** Las dos líneas de asignación del total no irían más
			* Modificación 9/9/2002
			** 			loRsEmpFijo.Fields("TotalImp").Value		= lnEmpTotal
			** 			loRsEmpFijo.Fields("TotalImpBase").Value	= lnEmpTotalBase
			* Fin Modificación 9/9/2002

			*-- La fecha de Vto del BP se calcula en el Ajuste
			If This.Estado <> estado_bp_correcto and This.Estado <> estado_bp_correctoajuste
				lors.Fields("FhVtoBoleto").Value = null
			EndIf 

		endif


		** Alejandro Valente 14/11/2006
		** Comparo el Iva de los artículos de la Empresa con el Iva informado por el proveedor
		If This.IsOk
			if loTotalIvaEmpresa.recordcount > 0
				llContinua = .T.
				loTotalIvaEmpresa.movefirst
				do while not loTotalIvaEmpresa.eof
					lnIdImp = loTotalIvaEmpresa.fields("IdImp").value
					lnImporte = loTotalIvaEmpresa.fields("Importe").value
					lnIva = loTotalIvaEmpresa.fields("Iva").value

					lcfilter = "Idimp = " + alltrim(str(lnIdImp))

					loTotalIvaProveedor .filter = lcfilter
					** 29/11/2006 Si existe un valor en la Empresa con importe e Iva > 0 que no fué informado por el proveedor, no sigo
					If loTotalIvaProveedor.recordcount = 0
						IF NOT (lnImporte = 0 AND lnIva = 0)
							llContinua = .F.
							exit
						EndIf
					Endif
					loTotalIvaEmpresa.movenext
				EndDo
			EndIf

			loTotalIvaProveedor.filter = ""

			If Not llContinua
				this.err.setnew( 191, "El Iva de los artículos no coincide con el informado por el Proveedor.")
			Endif
		Endif

		if used("ConceptoFijo")
			use in conceptofijo
		endif

		lors 			= null
		lorsempfijo 	= null
		lorsprofijo		= null
		lorsempvar		= null
		lorsprovar		= null
		lorsempfijoxart = null
		lorsempvarxart 	= null
		loTotalIvaEmpresa = null
		loTotalIvaProveedor = null

		return .t.
	endfunc

enddefine

**************************************************************************************
define class FacProvS as cwrapper olepublic
	**************************************************************************************
	*===================================================================
	function leercompletopartes(lcxmlerr,lcterminal,lcreqformats, lnidb, lnidmovp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_leercompletopartes(lnidb,lnidmovp);
			))
	endfunc

	*===================================================================
	function nuevocompleto(lcxmlerr,lcterminal,lcreqformats)
		*===================================================================
		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_nuevocompleto();
			))
	endfunc
	*===================================================================

	*===================================================================
	function insertar(lcxmlerr,lcterminal,lcreqformats,lcxml, lcpais)
		*===================================================================

		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_insertar(lcxml, lcpais);
			))
	endfunc
	*===================================================================


	*===================================================================
	function traerconceptofijo(lcxmlerr,lcterminal,lcreqformats,lnidb,lltodos)
		*===================================================================

		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_traerconceptofijo(lnidb,lltodos);
			))
	endfunc
	*===================================================================


	*===================================================================
	function traerconceptofijoart(lcxmlerr,lcterminal,lcreqformats,lnidb, lnidp)
		*===================================================================

		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_traerconceptofijoart(lnidb, lnidp);
			))
	endfunc
	*===================================================================

	*===================================================================
	function actualizar(lcxmlerr,lcterminal,lcreqformats, lnidb, lnidmovp, lnidbaj, lnidmovaj, lcts, lcpais)
		*===================================================================

		return this.retornarresultado( @lcxmlerr, ;
			iif(not this.iniciarinvocacion(lcterminal,lcreqformats), null, ;
			this.bizent.i_actualizar(lnidb, lnidmovp, lnidbaj, lnidmovaj, lcts, lcpais);
			))
	endfunc
	*===================================================================

enddefine

