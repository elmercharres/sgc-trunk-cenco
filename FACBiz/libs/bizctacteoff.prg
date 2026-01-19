* Entidad creada a partir de la entidad BizCtaCte

* BizCtaCte.Prg
* Clases para manejo de una entidad:
* Cuenta Corriente del Proveedor
* Desarrollado por: Martin Farias/Alejandro Valente
* Fecha: 19/02/2002

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class bizctacteoff As CbizEntPpal
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	nomentidad = "CtaCteOff"
	dataserver = "FAC_HIST"			&& apunta a FAC_HIST
	prefijosp  = "FACCtaCte_"

	autogenerarmsgbts = .T.

	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "CtaCteReempOff"
	NomSubEnt[2] = "CtaCteCancelOff"

	*===================================================================
	Function i_LeerxCBarra( lnTipoComp, lnCCComp, lnIdMovComp)
		*===================================================================
		* Devuelve los N registros una entidad existente tipo detalle
		* que corresponden a la cabecera especificada por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcLeer( "LeerxCBarra", lnTipoComp, lnCCComp, lnIdMovComp)
			Return This.Res.Save()
		Endif
	EndFunc

		*===================================================================
	Function i_leercompleto(lnId)
		*===================================================================
		* Devuelve una entidad existente con sus detalles

		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.leer(lnId)

		*-- Lee detalle
		If This.IsOk
			*!*				With This.CrearSubEnt( "CtaCteCancel")  && crea subentidad, le asocia Res, etc
			*!*					If not .LeerN(lnId)
			*!*						This.Err.SetFrom( .Err)
			*!*					EndIf
			*!*				EndWith
		Endif

		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
	*===================================================================


	*===================================================================
	Function i_NuevoCompleto()
		*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.nuevo()

		*-- Lee detalle
		If This.IsOk
			*!*					With This.CrearSubEnt( "CtaCteCancel")  && crea subentidad, le asocia Res, etc
			*!*						If not .NuevoV()  && estructura vacía de detalles
			*!*							This.Err.SetFrom( .Err)
			*!*						EndIf
			*!*					EndWith
		Endif

		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Protected Function cursortoresource(lcNombreCursor, lcNombreTabla, llConSchema)
		*===================================================================
		* Carga la tabla lcNombreTabla en un Resource a partir del cursor
		* lcNombreCursor
		*
		* Input:
		* lcNombreCursor: Cursor de donde tomar los datos
		* lcNombreTabla: Tabla de datos a crear en el Resource
		*
		* Output:
		* Resource
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes

		* Carga el cursor en un Resource y obtiene el XML
		loRes = This.Global.GetResource()
		If Not llConSchema
			loRes.SetReqFormats("TS.ATT")
		Endif
		loRes.AddCursor (lcNombreCursor, lcNombreTabla)

		If loRes.err.Value <> 0
			This.err.setfrom(loRes.err)
			Return Null
		Else
			Return loRes
		Endif

	Endfunc
	*===================================================================

	*===========================================================
	Function i_CrearCursores()
		*===========================================================
		* Crea el cursor para los primeros parámetros
		Local Res1, cXml1
		Create Cursor curctacte ( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idp i,;
			Division i,;
			Estado c(1) Null,;
			CC i,;
			idTipoCompInt i,;
			idbCompInt i,;
			idMovInt i,;
			fhgener T,;
			idtipocompExt i,;
			nrocompExt c(13),;
			fhvto T Null,;
			fhimpcont T,;
			idNroRaiz i Null,;
			idNroAsoc i Null ,;
			IdTipoCompAsoc i Null,;
			IdbCompAsoc i Null,;
			Nivel i Null,;
			IdMovAsoc i Null,;
			moneda i Null,;
			CoefMoneda Y Null,;
			MontoMonedaOrigen Y Null,;
			MontoActual Y,;
			MontoNeto Y,;
			Impuestos Y,;
			MontoBruto Y;
			)


		Res1 = This.Global.GetResource()
		Res1.SetReqFormats("DS.ADO")
		Res1.AddCursor ("CurCtaCte", "CtaCte")

		cXml1 = Res1.Save()

		Use In curctacte

		Res1 = Null
		
		Return cXml1
	Endfunc

	*===========================================================
	Function i_CrearCursoresReemp()
		*===========================================================
		* Crea el cursor para los primeros parámetros
		Local Res1,cXml1
		Create Cursor curctacte ( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idp i,;
			Division i,;
			Estado c(1) Null,;
			CC i,;
			idTipoCompInt i,;
			idbCompInt i,;
			idMovInt i,;
			fhgener T,;
			idtipocompExt i,;
			nrocompExt c(13),;
			fhvto T Null,;
			fhimpcont T,;
			idNroRaiz i Null,;
			idNroAsoc i Null ,;
			IdTipoCompAsoc i Null,;
			IdbCompAsoc i Null,;
			IdMovAsoc i Null,;
			Nivel i Null,;
			moneda i Null,;
			CoefMoneda Y Null,;
			MontoMonedaOrigen Y Null,;
			MontoActual Y,;
			MontoNeto Y,;
			Impuestos Y,;
			MontoBruto Y;
			)


		Res1 = This.Global.GetResource()
		Res1.SetReqFormats("DS.ADO")
		Res1.AddCursor ("CurCtaCte", "CtaCte")


		* Crea el cursor para los documentos a reemplazar
		Create Cursor CurDocReemp ( 	;
			IdNro i,;
			idtipocompReem i,;
			idbcompReem i,;
			idmovReem i,;
			fhReem d Null,;
			TS c(24);
			)


		Res1.AddCursor ("CurDocReemp", "CtaCteReemp")
		cXml1 = Res1.Save()

		Use In curctacte
		Use In CurDocReemp

		Res1 = Null

		Return cXml1

	Endfunc

	*===========================================================
	Function i_CrearCursoresCancel()
		*===========================================================
		Local Res1,cXml1
		* Crea el cursor para los primeros parámetros
		Create Cursor curctacte ( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idp i,;
			Division i,;
			Estado c(1) Null,;
			CC i,;
			idTipoCompInt i,;
			idbCompInt i,;
			idMovInt i,;
			fhgener T,;
			idtipocompExt i,;
			nrocompExt c(13),;
			fhvto T Null,;
			fhimpcont T,;
			idNroRaiz i Null,;
			idNroAsoc i Null ,;
			IdTipoCompAsoc i Null,;
			IdbCompAsoc i Null,;
			IdMovAsoc i Null,;
			Nivel i Null,;
			moneda i Null,;
			CoefMoneda Y Null,;
			MontoMonedaOrigen Y Null,;
			MontoActual Y,;
			MontoNeto Y,;
			Impuestos Y,;
			MontoBruto Y;
			)

		Res1 = This.Global.GetResource()
		Res1.SetReqFormats("DS.ADO")
		Res1.AddCursor ("CurCtaCte", "CtaCte")

		* Crea el cursor para los documentos a cancelar
		Create Cursor curCtaCteCancel ( 	;
			IdNro i,;
			FhCancel d Null,;
			idtipocompCancel i,;
			idbcompCancel i,;
			idmovCancel i,;
			MontoCancel Y,;
			TS c(24);
			)


		Res1.AddCursor ("CurCtaCteCancel", "CtaCteCancel")
		cXml1 = Res1.Save()

		Use In curctacte
		Use In curCtaCteCancel

		Res1 = Null

		Return cXml1

	Endfunc

	*===================================================================
	Function i_listarxdocraiz(lnTipoDocRaiz, lnNroDocRaiz,lnIdMovRaiz)
		*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXDocRaiz",lnTipoDocRaiz, lnNroDocRaiz,lnIdMovRaiz)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_listarxfechagen(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhGenerDesde,ldFhGenerHasta)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXFechaGen",lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhGenerDesde,ldFhGenerHasta)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_listarxfechaimp(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhImpContDesde,ldFhImpContHasta)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXFechaImp",lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhImpContDesde,ldFhImpContHasta)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_listarxfechavto(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldfhvtodesde,ldfhvtohasta)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXFechaVto",lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldfhvtodesde,ldfhvtohasta)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_listarxpendiente(lnIdP,lnDivision,lnEmpresa,lnRegion,ldfhvto)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXPendiente",lnIdP,lnDivision,lnEmpresa,lnRegion,ldfhvto)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	*!* Modificado el 02/10/2003 para la generación de OP por Grupo de Pagos
	*!* Function i_ListarPendientexTipo(lnIdP,lnDivision,lnEmpresa,lnRegion,ldfhvto,lnTipoComp)
	Function i_ListarPendientexTipo(lnIdP,lnEmpresa,lnRegion,ldfhvto,lnTipoComp,lcXMLDiv,lcTagDiv)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*!*If This.ProcListarEx("ListarPendientexTipo",lnIdP,lnDivision,lnEmpresa,lnRegion,ldfhvto,lnTipoComp)
		If This.ProcListarEx("ListarPendientexTipo",lnIdP,lnEmpresa,lnRegion,ldfhvto,lnTipoComp,lcXMLDiv,lcTagDiv)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarPendienteParaBaja(lnIdP,lnDivision,lnEmpresa,lnRegion)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarPendienteBaja",lnIdP,lnDivision,lnEmpresa,lnRegion)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_listarxmonto(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnmontobrutodesde,lnmontobrutohasta)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXMontoBruto",lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnmontobrutodesde,lnmontobrutohasta)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*==============================================================================================
	Function i_listarxtipodoc(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnTipoDocInt)
		*==============================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXTipoDoc",lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnTipoDocInt)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*=====================================================================================================
	Function i_ListarXDocExt(lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnTipoComp,lnTipoDoc,lnNroComp,lnIdb)
		*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxDocExt",lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,;
				lnTipoComp,lnTipoDoc,lnNroComp,lnIdb)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*=====================================================================================================
	Function i_listarxdocint(lnTipoDoc,lnnrocc,lnNroComp)
		*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarxDocInt",lnTipoDoc,lnnrocc, lnNroComp)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*=====================================================================================================
	Function i_listarxFhDesdeHasta(lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnIdb)
		*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxFhDesdeHasta",lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnIdb)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*====================================================================
	Function i_eliminar( lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		*====================================================================
		* [BASE] Puede agregarsele validación en las entidades concretas
		* (invocar a DODEFAULT despues de validar)
		* Elimina una entidad principal (y sus subentidades) por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.IsOk
			This.eliminar(lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		Endif
		Return ''

	Endfunc

	*====================================================================
	Function i_EliminarReemp(lnTipoDocInt,lnidBDocInt,lnidMovInt)
		*====================================================================
		If This.RevertirReemplazar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
			This.eliminar( lnTipoDocInt,lnidBDocInt,lnidMovInt)
		Endif
		Return ''
	Endfunc

	*====================================================================
	Function i_EliminarCancel(lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		*====================================================================
		
		If This.RevertirCancelar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
			This.eliminar(lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		Endif
		Return ''
	Endfunc

	*=====================================================================
	Function RevertirCancelar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
		*=====================================================================
		* Invoca al SP EliminarCancel
		*

		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('RevertirCancelar',lnTipoDocInt,lnidBDocInt,lnidMovInt)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return This.IsOk

	Endfunc

	*=====================================================================
	Function ActualizarOK(lnIdTipoComp, lnIdb, lnIdMov)
		*=====================================================================
		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('ActualizarOK',lnIdTipoComp, lnIdb, lnIdMov)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return This.IsOk
	Endfunc

	*=====================================================================
	Function ActualizarIncompleto(lnIdTipoComp, lnIdb, lnIdMov, lcTs)
		*=====================================================================
		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('ActualizarIncompleto',lnIdTipoComp, lnIdb, lnIdMov, lcTs)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return This.IsOk
	Endfunc

	*=====================================================================
	Function i_ActualizarNroCompExt(lnIdTipoComp, lnIdb, lnIdMov, lcNroCompExt, lcTs)
		*=====================================================================
		If InList(lnIdTipoComp, TIPOCOMP_PR,TIPOCOMP_BOLETOPAGO) then
			With This.Global.getcmd( This.dataserver, This.prefijosp)
				If Not .execute('ActualizarNroCompExt',lnIdTipoComp, lnIdb, lnIdMov, lcNroCompExt, lcTs)
					This.err.setfrom(.err)
				Endif
			EndWith
		Else
			This.err.SetNew( 152, "No se espera este Tipo de Comprobante en esta rutina")
		EndIf
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*=====================================================================
	Function ActualizarTS(lnIdTipoComp, lnIdb, lnIdMov, lcTs)
		*=====================================================================
		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('ActualizarTS',lnIdTipoComp, lnIdb, lnIdMov, lcTs)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return This.IsOk
	Endfunc


	*=====================================================================
	Function RevertirReemplazar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
		*=====================================================================
		* Invoca al SP EliminarCancel
		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('RevertirReemplazar',lnTipoDocInt,lnidBDocInt,lnidMovInt)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return This.IsOk
	Endfunc

	*====================================================================
	Function i_Reemplazar(lcXml)
	*====================================================================
		Local loRs As adodb.recordset
		Local lcRet
		Local loSubent
		Local ldFecha 

		lcRet = ""

		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.MoveFirst
				Do While Not loRs.Eof
					If Empty(loRs.Fields("IdNro").Value) Or Isnull(loRs.Fields("IdNro").Value)
						This.ObtenerId(.T.)
					Endif
					*!* 23/10/2002 
					ldFecha = loRs.Fields("fhimpcont").Value 
					If This.IsOk
						With This.Res.GetRs("CtaCteReemp")
							.filter = "idnro = " + alltrim(Str(loRs.Fields("IdNro").Value))
							If .RecordCount > 0
								.MoveFirst
								Do While Not .Eof
									.Fields("fhReem").Value = ldFecha 
									.MoveNext
								EndDo
								.filter = "" 
								.MoveFirst
							Endif
						Endwith
					EndIf
					*!* 23/10/2002 
					lcRet = This.Insertar()
					If Not This.IsOk
						Exit
					Endif
					loRs.MoveNext
				Enddo
			Endif
		Endif

		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Insertar()
				If Not loSubEnt.IsOk
					This.err.setfrom( loSubEnt.err, loSubEnt.err.Value)
					Exit
				Endif
			Next
		Endif

		loRs     = Null
		loSubEnt = Null

		Return Iif(This.IsOk, lcRet, Null)

	Endfunc

	*===================================================================
	Function ObtenerId(llSubent)
		*===================================================================
		Local lnContador

		lnContador = This.ObtenerIdInterno()

		* No se puede usar el estandar porque se está invocando a ObtenerId
		* dentro de un ciclo y en ese caso no puede desplazarse dentro del RS
		If This.IsOk
			If llSubent
				This.AsignaId(lnContador, "IdNro")
			Else
				With This.Res.GetRs(This.NomTabla)
					If .RecordCount > 0
						.Fields("IdNro").Value = lnContador
					Endif
				Endwith
			Endif
		Endif

		Return lnContador
	Endfunc

	*===================================================================
	Function i_ObtenerIdInterno()
	*===================================================================
		Return Str(This.ObtenerIdInterno())
	EndFunc

	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lnContador

		With This.CrearNuevaEnt("Contador")
			lnContador = .ObtenerNroCtaCte()
			If Not .IsOk
				This.err.setfrom( .err, .err.Value)
			Endif
		Endwith

		Return Iif(This.IsOk, lnContador, Null)
	Endfunc

	*===================================================================
	Function ObtenerIdInternoNA(lnCantidad)
	*===================================================================
		Local lnContador

		With This.CrearNuevaEnt("Contador")
			lnContador = .ObtenerNroCtaCteNA(lnCantidad)
			If Not .IsOk
				This.err.setfrom( .err, .err.Value)
			Endif
		Endwith

		Return Iif(This.IsOk, lnContador, Null)
	Endfunc

	*====================================================================
	Function i_Cancelar(lcXml)
	*====================================================================
		*-- procesa para el objeto actual
		Local lcRet
		Local loSubEnt
		Local ldFecha 
		LOCAL loRs
		
		lcRet = ""

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				ldFecha = loRs.Fields("fhimpcont").Value 
				If Empty(loRs.Fields("IdNro").Value) Or Isnull(loRs.Fields("IdNro").Value)
					This.ObtenerId(.T.)
				Endif
				lcRet = This.Insertar()
			Endif
		Endif

		If This.IsOk
			With This.Res.GetRs("CtaCteCancel")
				If .RecordCount > 0
					.MoveFirst
					Do While Not .Eof
						.Fields("FhCancel").Value = ldFecha 
						.MoveNext
					Enddo
					.MoveFirst
				Endif
			Endwith
		Endif

		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Insertar()
				If Not loSubEnt.IsOk
					This.err.setfrom( loSubEnt.err, loSubEnt.err.Value)
					Exit
				Endif
			Next
		Endif

		loSubEnt = Null
		loRs     = Null

		Return Iif(This.IsOk, lcRet, Null)

	Endfunc

	*===================================================================
	Function i_insertar( lcXml)
	*===================================================================
		Local loRs As adodb.recordset
		Local lcRet
		
		lcRet = Null

		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.MoveFirst
				Do While Not loRs.Eof
					If Empty(loRs.Fields("IdNro").Value) Or Isnull(loRs.Fields("IdNro").Value)
						This.ObtenerId(.F.)
					Endif
					lcRet = This.Insertar()
					If Not This.IsOk
						Exit
					Endif
					loRs.MoveNext
				Enddo
			Endif
		Endif

		loRs = Null

		Return Iif(This.IsOk, lcRet, Null)

	Endfunc

	*===================================================================
	Function Insertar()
		*===================================================================
		Local loRs As adodb.recordset
*!*			Local lnIdTipoCompAsoc, lnIdbCompAsoc, lnIdMovAsoc
		Local lcRet

		loRs = This.Res.GetRs(This.NomTabla)
		If This.IsOk And loRs.RecordCount > 0

*!*				lnIdTipoCompAsoc	= loRs.Fields("IdTipoCompAsoc").Value
*!*				lnIdbCompAsoc		= loRs.Fields("IdbCompAsoc").Value
*!*				lnIdMovAsoc			= loRs.Fields("IdMovAsoc").Value

*!*				If Isnull(lnIdMovAsoc) Or Empty(lnIdMovAsoc)
*!*					loRs.Fields("IdNroRaiz").Value 	= loRs.Fields("IdNro").Value
*!*					loRs.Fields("Nivel").Value 		= 1
*!*				Else
*!*					lcNomTabla = This.NomTabla
*!*					This.NomTabla = "CtaCteComp"
*!*					If This.ProcLeer("LeerXComp", lnIdTipoCompAsoc, lnIdbCompAsoc, lnIdMovAsoc	)
*!*						With This.Res.GetRs(This.NomTabla)
*!*							If .RecordCount > 0
*!*								loRs.Fields("IdNroAsoc").Value 	= .Fields("IdNro").Value
*!*								loRs.Fields("IdNroRaiz").Value 	= .Fields("IdNroRaiz").Value
*!*								loRs.Fields("Nivel").Value		= .Fields("Nivel").Value + 1
*!*							Else
*!*								This.err.SetNew( 150, "Cta. Cte. No se encontró el documento asociado")
*!*							Endif
*!*						Endwith
*!*					Endif
*!*					This.NomTabla = lcNomTabla
*!*				Endif
			If IsNull(loRs.Fields("Estado").Value) or Empty(loRs.Fields("Estado").Value)
				loRs.Fields("Estado").Value = "A"
			EndIf

			If This.IsOk
				** Redondea a 2 Decimales los Importes
				loRs.Fields("MontoNeto").Value 			= Round(loRs.Fields("MontoNeto").Value, REDONDEO_TOTAL )
				loRs.Fields("Impuestos").Value 			= Round(loRs.Fields("Impuestos").Value, REDONDEO_TOTAL )
				loRs.Fields("MontoBruto").Value 		= Round(loRs.Fields("MontoBruto").Value, REDONDEO_TOTAL )
				loRs.Fields("MontoMonedaOrigen").Value 	= Round(loRs.Fields("MontoMonedaOrigen").Value, REDONDEO_TOTAL )
				loRs.Fields("MontoActual").Value 		= Round(loRs.Fields("MontoActual").Value, REDONDEO_TOTAL )
			Endif

			If This.IsOk
				lcRet = This.ProcInsertar()
			Endif
		Endif

		loRs = Null

		Return Iif(This.IsOk,lcRet,Null)

	Endfunc


	*===================================================================
	Function i_ListarXPeriodo(lnEmpresa,lnRegion,lnIdProv,lnDivision,lcTipoPartida,ldFechaDesde,ldFechaHasta)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXPeriodo",lnEmpresa,lnRegion,lnIdProv,lnDivision,lcTipoPartida,ldFechaDesde,ldFechaHasta)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXPeriodoTipoDoc(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnTipoComp,lcDoc)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXPeriodoTipoDoc",lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnTipoComp,lcDoc)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXPeriodoMontoBruto(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXPeriodoMontoBruto",lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXPeriodoMontoNeto(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXPeriodoMontoNeto",lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeuda(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeuda",lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaACT(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaACT",lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarXDeudaTipoDoc(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaTipoDoc",lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaMtoBruto(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaMtoBruto",lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaMtoNeto(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaMtoNeto",lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxCompExt(idtipocompExt, nrocompExt)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarxCompExt",idtipocompExt, nrocompExt)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_LeerXComp( tnIdTipoComp, tnIdb, tnIdMov )
		*===================================================================
		* Devuelve el XML con los datos del comprobante de la Cta. Cte.
		*-------------------------------------------------------------------
		This.ProcLeer( "LeerXComp", tnIdTipoComp, tnIdb, tnIdMov )
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function i_LeerXCompExt( tnIdp, tnDivision, tnIdb, tnIdMov )
		*===================================================================
		* Devuelve el XML con los datos del comprobante de la Cta. Cte.
		*-------------------------------------------------------------------
		This.ProcLeer( "LeerXCompExt", tnIdp, tnDivision, tnIdb, tnIdMov )
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function i_ListarAsoc(lnidNro,lnidNroRaiz,lnIdTipoComp,lnIdb,lnIdMov)
		*===================================================================
		* Devuelve una lista XML de documentos asociados
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcListarEx("ListarAsoc",lnidNro,lnidNroRaiz,lnIdTipoComp,lnIdb,lnIdMov)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_ListarCancel(lnidNro)
		*===================================================================
		* Devuelve una lista XML de documentos cancelados
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcListar("ListarCancel",lnidNro)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_ListarReem(lnidNro)
		*===================================================================
		* Devuelve una lista XML de documentos Reemplazados
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcListar("ListarReem",lnidNro)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_CompararMontos(lnIdb, lnIdTipoComp, lnidNota, lnIdEmpresa, lnIdRegion)
		*===================================================================
		If Not This.procejecutar( "CompararMontos", lnIdb, lnIdTipoComp, lnidNota, lnIdEmpresa, lnIdRegion)
			This.err.SetNew( 151, 'No se pudieron comparar los montos de la factura Pro-forma')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxDeuda_Comp(lnEmpresa,lnRegion,ldDesde,ldHasta,lxProv,lxTagProv)
		*===================================================================
		* Devuelve una lista XML de documentos Reemplazados
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxDeuda_Comp",lnEmpresa,lnRegion,ldDesde,ldHasta,lxProv,lxTagProv)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================

	*===================================================================
	Function i_ListarXDeudaProv(lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaProv",lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaTipoDocP(lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaTipoDocP",lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaMtoBrP(lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaMtoBrP",lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXDeudaMtoNtoPr(lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*===================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXDeudaMtoNtoPr",lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
*!*	Function i_RPTListar(lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lnCancelatorios, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta, lcApertura)
	Function i_RPTListar(lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta)
	*===================================================================
		*-- Para  Reportes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		If This.proclistarEx( "RPTListar",lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lnCancelatorios, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta, lcApertura)
		If This.proclistarEx( "RPTListar",lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	* Agregado para E-BuyPlace 
	*===================================================================
	Function i_RPTListarEBuy(lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
	*===================================================================
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx( "RPTListarEBuy",lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_RPTListarPendEBuy(lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
	*===================================================================
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx( "RPTListarPendEBuy",lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	*===================================================================
	* Fin Agregado para E-BuyPlace 
	*===================================================================

	*===================================================================
	Function i_ValidarPagPend( tnIdEmpresa, tnIdP )
	*===================================================================
		*-- Valida si el Proveedor tiene pagos Nacionales Pendientes
		Local lcXml, lcTableStruct, loRes, lcRet, lnIdbH

		lcXml = This.InvocarOtraApp( , 'MNL', 'CC', 'ListarxTipoBoca', "H")
		If This.IsOk
			lcTableStruct = "Idb I, IdEmpresa I"

			loRes = This.Global.GetResource()
			loRes.SetTableDef( 0, , ,"CCHolding", lcTableStruct)
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXml)
			IF Not loRes.IsOk
				This.Err.SetFrom( loRes.Err, loRes.Err.Value)
			EndIf
			If This.IsOk
				Locate For IdEmpresa = tnIdEmpresa
				If Not Found()
					This.Err.SetNew( , "No se encuentra el CC de Holding" )
				Else
					lnIdbH = CCHolding.Idb
					lcRet = This.ProcEjecutarRet( "ValidarPagPend", tnIdEmpresa, tnIdP, lnIdbH)
				EndIf
			EndIf
		EndIf
		
		Return Iif(This.IsOk, lcRet, Null)
	EndFunc
	*===================================================================

	*===================================================================
	Function i_ListarDeudaOP(lnIdP, ldFecha, lcOpcion)
	*===================================================================
		* Devuelve una lista XML de registros
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarDeudaOP",lnIdP, ldFecha, lcOpcion)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarDeuda_ON(lnIdEmpresa,	lnIdRegion, lnIdp, lnDivision, lcTipoDeuda)
	*===================================================================
		Return This.ProcEjecutarRet( "ListarDeuda_ON", lnIdEmpresa,	lnIdRegion, lnIdp, lnDivision, lcTipoDeuda)
	EndFunc

	
	*===================================================================
	Function i_ListarCtaCte(lnEmpresa , lnRegion ,ldFechaDesde , ldFechaHasta,;
			 lnIdProv,lnDivision,lnIdb,lnTipoDoc,lnTipoCompDet,lnNroComp ,lnMontoSImp,;
			 lnMontoTotal,  lnIdbCompSec , lnNroCompSec,lcOrden )


		If This.ProcListarEx("ListarXCtaCte",lnEmpresa , lnRegion ,ldFechaDesde , ldFechaHasta,;
			 lnIdProv,lnDivision,lnIdb,lnTipoDoc,lnTipoCompDet,lnNroComp ,lnMontoSImp,;
			 lnMontoTotal , lnIdbCompSec, lnNroCompSec,lcOrden )
			
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)


	Endfunc
	*===============================================================================
	Function i_ListarCompPagar (lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ) 
			This.ProcListarEx("ListarCompPagar ",lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ) 
	Return Iif(This.IsOk, this.Res.Save(), Null)

	*===============================================================================
	Function i_ListarCompPagarNro(tnIdTipoCompInt,tnIdbCompInt,tnIdMovInt, lnIdRegion)
			This.ProcListarEx("ListarCompPagarNro",tnIdTipoCompInt,tnIdbCompInt,tnIdMovInt, lnIdRegion)
	Return Iif(This.IsOk, this.Res.Save(), Null)
	*===============================================================================
	Function i_ListarCompPagarBloq (lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ) 
			This.ProcListarEx("ListarCompPagarBloq",lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ) 
	Return Iif(This.IsOk, this.Res.Save(), Null)

	*===============================================================================


Enddefine

**************************************************************************************
Define Class ctacteoff As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_listar();
			))
	Endfunc
	*===================================================================
	Function leer(lcXmlErr,lcTerminal,lcReqFormats,lnidNro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_leer(lnidNro);
			))
	Endfunc
	*===================================================================
	Function LeerxCBarra(lcXmlErr,lcTerminal,lcReqFormats,lnTipoComp, lnCCComp, lnIdMovComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_LeerxCBarra(lnTipoComp, lnCCComp, lnIdMovComp);
			))
	Endfunc
	*===================================================================
	Function nuevo(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_nuevo();
			))
	Endfunc
	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml1)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_insertar(lcXml1);
			))
	Endfunc
	*===================================================================
	Function Reemplazar(lcXmlErr,lcTerminal,lcReqFormats,lcXml1)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_Reemplazar(lcXml1);
			))
	Endfunc
	*===================================================================
	Function Cancelar(lcXmlErr,lcTerminal,lcReqFormats,lcXml1)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_Cancelar(lcXml1);
			))
	Endfunc
	*===================================================================
	Function modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_modificar(lcXml);
			))
	Endfunc
	*===================================================================
	Function ActualizarNroCompExt(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdMov,lcNroCompExt,lcTs)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ActualizarNroCompExt(lnIdTipoComp,lnIdb,lnIdMov,lcNroCompExt,lcTs);
			))
	Endfunc
	*===================================================================
	Function EliminarReemp(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt,lnidBDocInt,lnidMovInt)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_EliminarReemp(lnIdTipoCompInt,lnidBDocInt,lnidMovInt);
			))
	Endfunc
	*===================================================================
	Function EliminarCancel(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_EliminarCancel(lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion);
			))
	Endfunc
	*===================================================================
*!* 23/10/2002 
*!*		Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt,lnidBDocInt,lnidMovInt)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.RetornarResultado( @lcXmlErr, ;
*!*				iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
*!*				this.BizEnt.i_Eliminar(lnIdTipoCompInt,lnidBDocInt,lnidMovInt);
*!*				))
*!*		Endfunc
	*===================================================================
	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_Eliminar(lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion);
			))
	Endfunc
	*===================================================================
*!* 23/10/2002 
	Function CrearCursores(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_CrearCursores();
			))
	Endfunc
	*===================================================================
	Function CrearCursoresReemp(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_CrearCursoresReemp();
			))
	Endfunc
	*===================================================================
	Function CrearCursoresCancel(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_CrearCursoresCancel();
			))
	Endfunc
	*===================================================================
	Function ObtenerIdInterno(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ObtenerIdInterno();
			))
	Endfunc
	*===================================================================
	Function existe(lcXmlErr,lcTerminal,lcReqFormats,lnidtipopago)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_existe(lnidtipopago);
			))
	Endfunc
	*===================================================================
	Function leercompleto(lcXmlErr,lcTerminal,lcReqFormats,lnId)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_leercompleto(lnId);
			))
	Endfunc
	*===================================================================
	Function nuevocompleto(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_NuevoCompleto();
			))
	Endfunc
	*===================================================================
	Function listarxdocraiz(lcXmlErr,lcTerminal,lcReqFormats,lnTipoDocRaiz, lnNroDocRaiz,lnIdMovRaiz )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxdocraiz(lnTipoDocRaiz, lnNroDocRaiz,lnIdMovRaiz);
			))
	Endfunc
	*===================================================================
	Function listarxfechagen(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhGenerDesde,ldFhGenerHasta )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxfechagen(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhGenerDesde,ldFhGenerHasta);
			))
	Endfunc
	*===================================================================
	Function listarxfechaimp(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhImpContDesde,ldFhImpContHasta )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxfechaimp(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldFhImpContDesde,ldFhImpContHasta);
			))
	Endfunc
	*===================================================================
	Function listarxfechavto(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldfhvtodesde,ldfhvtohasta )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxfechavto(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,ldfhvtodesde,ldfhvtohasta);
			))
	Endfunc
	*===================================================================
	Function listarxPendiente(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion, ldfhvto )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxpendiente(lnIdP,lnDivision,lnEmpresa,lnRegion,ldfhvto);
			))
	Endfunc
	*===================================================================
	*!*Function ListarPendientexTipo(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion, ldfhvto, lnTipoComp )
	Function ListarPendientexTipo(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnEmpresa,lnRegion, ldfhvto, lnTipoComp, lcXMLDiv, lcTagDiv )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarPendientexTipo(lnIdP,lnEmpresa,lnRegion,ldfhvto, lnTipoComp, lcXMLDiv, lcTagDiv);
			))
	Endfunc
	*===================================================================
	Function ListarPendienteParaBaja(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarPendienteParaBaja(lnIdP,lnDivision,lnEmpresa,lnRegion);
			))
	Endfunc
	*===================================================================
	Function listarxmonto(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnmontobrutodesde,lnmontobrutohasta )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxmonto(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnmontobrutodesde,lnmontobrutohasta);
			))
	Endfunc
	*===================================================================
	Function listarxtipodoc(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnTipoDocInt )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxtipodoc(lnIdP,lnDivision,lnEmpresa,lnRegion,lcHistoricoVigente,lnmontobrutodesde,lnTipoDocInt);
			))
	Endfunc
	*===================================================================
	Function ListarXDocExt(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnTipoComp,lnTipoDoc,lnNroComp,lnIdb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDocExt(lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnTipoComp,lnTipoDoc,lnNroComp,lnIdb);
			))
	Endfunc

	*===================================================================
	Function listarxdocint(lcXmlErr,lcTerminal,lcReqFormats,lnTipoDoc,lnnrocc,lnNroComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_listarxdocint(lnTipoDoc,lnnrocc,lnNroComp);
			))
	Endfunc
	*===================================================================
	Function listarxFhDesdeHasta(lcXmlErr,lcTerminal,lcReqFormats,lnIdP,lnDivision,lnEmpresa,lnRegion,lcFhDesde,lcFhHasta,lnIdb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_listarxFhDesdeHasta(lnIdP,lnDivision,lnEmpresa,lnRegion,;
			lcFhDesde,lcFhHasta,lnIdb);
			))
	Endfunc
	*===================================================================
	Function ListarXPeriodo(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnIdProv,lnDivision,lcTipoPartida,ldFechaDesde,ldFechaHasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXPeriodo(lnEmpresa,lnRegion,lnIdProv,lnDivision,lcTipoPartida,ldFechaDesde,ldFechaHasta);
			))
	Endfunc

	*===================================================================
	Function ListarXPeriodoTipoDoc(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,;
			ldFechaHasta,lnTipoComp,lcDoc)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXPeriodoTipoDoc(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnTipoComp,lcDoc);
			))
	Endfunc

	*===================================================================
	Function ListarXPeriodoMontoBruto(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,;
			ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXPeriodoMontoBruto(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc);
			))
	Endfunc

	*===================================================================
	Function ListarXPeriodoMontoNeto(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,;
			ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXPeriodoMontoNeto(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaDesde,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcDoc);
			))
	Endfunc

	*===================================================================
	Function ListarXDeuda(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc ,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeuda(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaACT(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc ,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaACT(lnIdProv,lnDivision,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaTipoDoc(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaTipoDoc(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaMtoBruto(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaMtoBruto(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaMtoNeto(lcXmlErr,lcTerminal,lcReqFormats,lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaMtoNeto(lnIdProv,lnDivision,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc

	*===================================================================
	Function ListarxCompExt(lcXmlErr,lcTerminal,lcReqFormats, idtipocompExt, nrocompExt)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarxCompExt(idtipocompExt, nrocompExt);
			))
	Endfunc
	*===================================================================
	Function LeerXComp(lcXmlErr,lcTerminal,lcReqFormats, tnIdTipoComp, tnIdb, tnIdMov )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr							,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null	,;
			this.BizEnt.i_LeerXComp( tnIdTipoComp, tnIdb, tnIdMov )			;
			))
	Endfunc
	*===================================================================
	Function LeerXCompExt(lcXmlErr,lcTerminal,lcReqFormats, tnIdp, tnDivision, tnIdb, tnIdMov )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr							,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null	,;
			this.BizEnt.i_LeerXCompExt( tnIdp, tnDivision, tnIdb, tnIdMov )	;
			))
	Endfunc
	*===================================================================
	Function ListarAsoc(lcXmlErr,lcTerminal,lcReqFormats,lnidNro,lnidNroRaiz,lnIdTipoComp,lnIdb,lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarAsoc(lnidNro,lnidNroRaiz,lnIdTipoComp,lnIdb,lnIdMov);
			))
	Endfunc
	*===================================================================
	Function ListarCancel(lcXmlErr,lcTerminal,lcReqFormats,lnidNro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarCancel(lnidNro);
			))
	Endfunc
	*===================================================================
	Function ListarReem(lcXmlErr,lcTerminal,lcReqFormats,lnidNro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarReem(lnidNro);
			))
	Endfunc
	*===================================================================
	Function CompararMontos(lcXmlErr,lcTerminal,lcReqFormats, lnIdb, lnIdTipoComp, lnidNota, lnIdEmpresa, lnIdRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_CompararMontos(lnIdb, lnIdTipoComp, lnidNota, lnIdEmpresa, lnIdRegion);
			))
	Endfunc
	*===================================================================
	Function ListarxDeuda_Comp(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,ldDesde,ldHasta,lxProv,lxTagProv)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarxDeuda_Comp(lnEmpresa,lnRegion,ldDesde,ldHasta,lxProv,lxTagProv);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaProv(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc ,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaProv(lnEmpresa,lnRegion,lcTipoPartida,ldFechaHasta,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaTipoDocP(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaTipoDocP(lnEmpresa,lnRegion,ldFechaHasta,lnTipoComp,lntipocompdet,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc

	*===================================================================
	Function ListarXDeudaMtoBrP(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaMtoBrP(lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
	Function ListarXDeudaMtoNtoPr(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarXDeudaMtoNtoPr(lnEmpresa,lnRegion,ldFechaHasta,lnMontoDesde,lnMontoHasta,lcTipoPartida,lcDoc,lcDocVencidos);
			))
	Endfunc
	*===================================================================
*!*	Function RPTListar(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lnCancelatorios, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta, lcApertura)
	Function RPTListar(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListar(lnIdEmpresa, lnIdRegion, lnDetalle , lnAgrupados, lxUpdagramProv, lcTagProv, ldFhDesde, ldFhHasta);
			))
	EndFunc
	
	*===================================================================
	* Agregado para E-BuyPlace 
	*===================================================================
	Function RPTListarEBuy(lcXmlErr,lcTerminal,lcReqFormats, lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarEBuy(lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle); 
			))
	EndFunc

	*===================================================================
	Function RPTListarPendEBuy(lcXmlErr,lcTerminal,lcReqFormats, lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarPendEBuy(lnIdEmpresa, lnIdRegion, lnIdp, lnDivision, ldFhDesde, ldFhHasta, lnDetalle); 
			))
	EndFunc
	*===================================================================
	* Fin Agregado para E-BuyPlace 
	*===================================================================

	*====================================================================	
	Function ValidarPagPend(lcXmlErr, lcTerminal, lcReqFormats, tnIdEmpresa, tnIdP)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ValidarPagPend(tnIdEmpresa, tnIdP);
			))
	Endfunc
	*===================================================================	

	*===================================================================
	Function ListarDeudaOP(lcXmlErr,lcTerminal,lcReqFormats,lnIdP, ldFecha, lcOpcion )
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarDeudaOP(lnIdP, ldFecha, lcOpcion);
			))
	Endfunc

	*===================================================================
	Function ListarDeuda_ON(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lnIdp,lnDivision,lcTipoDeuda)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarDeuda_ON(lnIdEmpresa,lnIdRegion,lnIdp,lnDivision,lcTipoDeuda);
			))
	Endfunc
	*===================================================================
	Function ListarCtaCte(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa , lnRegion ,ldFechaDesde , ldFechaHasta,;
			 lnIdProv,lnDivision,lnIdb,lnTipoDoc,lnTipoCompDet,lnNroComp ,lnMontoSImp,;
			 lnMontoTotal,lnIdbCompSec,lnNroCompSec,lcOrden )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarCtaCte (lnEmpresa , lnRegion ,ldFechaDesde , ldFechaHasta,;
			 lnIdProv,lnDivision,lnIdb,lnTipoDoc,lnTipoCompDet,lnNroComp ,lnMontoSImp,;
			 lnMontoTotal,lnIdbCompSec,lnNroCompSec,lcOrden ;
			)))
	Endfunc
	*===================================================================
	Function ListarCompPagar (lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarCompPagar (lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ; 
			)))
	Endfunc
	*===================================================================
	Function ListarCompPagarNro (lcXmlErr,lcTerminal,lcReqFormats,tnIdTipoCompInt,tnIdbCompInt,tnIdMovInt, lnIdRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarCompPagarNro (tnIdTipoCompInt,tnIdbCompInt,tnIdMovInt, lnIdRegion)))
	Endfunc
	*===================================================================
		Function ListarCompPagarBloq (lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarCompPagarBloq (lcXml,lcTag ,lnidEmpresa , lnIdRegion , lnlnIdp , lcXmlDiv , lcTagDiv ,ldFhDesde , ldFhHasta ; 
			)))
	Endfunc
	*===================================================================


Enddefine


