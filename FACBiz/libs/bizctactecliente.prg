* BizCtaCte.Prg                                    
* Clases para manejo de una entidad:               
* Cuenta Corriente del Cliente                     
* Desarrollado por: Martin Farias/Alejandro Valente
* Fecha: 19/02/2002                                

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class bizctacteCliente As CbizEntPpal
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	nomentidad = "CtaCteCliente"
	dataserver = "FAC"			&& apunta a FAC
	prefijosp  = "FACCtaCteCli_"

	autogenerarmsgbts = .T.

	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "CtaCteCliReemp"
	NomSubEnt[2] = "CtaCteCliCancel"

	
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
	Function CrearCursores()
		Return this.i_CrearCursores()
	EndFunc

	*===========================================================
	Function i_CrearCursores()
		*===========================================================
		* Crea el cursor para los primeros parámetros
		Local loRes, lcXml
		
		*--Seba 03/08/2005
		Create Cursor curctacteCli ( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idCliente i,;
			idp i Null , ;
			Division i Null , ;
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
			MontoBruto Y,; 
			NumeroSAP C(18); 
			)


		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
		loRes.AddCursor ("CurCtaCteCli", "CtaCteCliente")

		lcXml = loRes.Save()

		Use In curctacteCli

		Res = Null
		
		Return lcXml
	Endfunc
	
	*===================================================================
	*-- 06/11/2006 Gabriel Gonzalez Creado para convertir las fechas en caracter
	Function CrearCursoresSAP()
		Return this.i_CrearCursoresSAP()
	EndFunc

	*===================================================================
	Function i_CrearCursoresSAP()
		*===========================================================
		* Crea el cursor para los primeros parámetros
		Local loRes, lcXml
		
		*--Seba 03/08/2005
		Create Cursor curctacteCli ( 	;
			IdNro 				i,;
			idEmpresa 			i,;
			idRegion 			i,;
			idCliente 			i,;
			idp 				i Null , ;
			Division 			i Null , ;
			Estado 				c(1) Null,;
			CC 					i,;
			idTipoCompInt 		i,;
			idbCompInt 			i,;
			idMovInt 			i,;
			fhgener 			C(18),;
			idtipocompExt 		i,;
			nrocompExt 			c(13),;
			fhvto 				C(19) Null,;
			fhimpcont 			C(19),;
			idNroRaiz 			i Null,;
			idNroAsoc 			i Null ,;
			IdTipoCompAsoc 		i Null,;
			IdbCompAsoc 		i Null,;
			Nivel 				i Null,;
			IdMovAsoc 			i Null,;
			moneda 				i Null,;
			CoefMoneda 			Y Null,;
			MontoMonedaOrigen 	Y Null,;
			MontoActual 		Y,;
			MontoNeto 			Y,;
			Impuestos 			Y,;
			MontoBruto 			Y,; 
			NumeroSAP 			C(18); 
			)


		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
		loRes.AddCursor ("CurCtaCteCli", "CtaCteCliente")

		lcXml = loRes.Save()

		Use In curctacteCli

		Res = Null
		
		Return lcXml
	Endfunc

	

	*===========================================================
	Function i_CrearCursoresReemp()
		*===========================================================
		* Crea el cursor para los primeros parámetros
		Local Res1,cXml1
		Create Cursor curctacteCli ( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idCliente i,;
			idp i Null,;
			Division i Null,;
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
		Res1.AddCursor ("CurCtaCte", "CtaCteCliente")


		* Crea el cursor para los documentos a reemplazar
		Create Cursor CurDocReemp ( 	;
			IdNro i,;
			idtipocompReem i,;
			idbcompReem i,;
			idmovReem i,;
			fhReem d Null,;
			TS c(24);
			)


		Res1.AddCursor ("CurDocReemp", "CtaCteCliReemp")
		cXml1 = Res1.Save()

		If Used ('curctacte') 
			Use In curctacte
		EndIf
		If Used ('CurDocReemp')		
			Use In CurDocReemp
		EndIf 
		
		Res1 = Null

		Return cXml1

	Endfunc

	*===========================================================
	Function i_CrearCursoresCancel()
	*===========================================================
	*--Sebas 08/08
	
		Local Res1,cXml1
		* Crea el cursor para los primeros parámetros
		Create Cursor CurCtaCteCli( 	;
			IdNro i,;
			idEmpresa i,;
			idRegion i,;
			idp i Null,;
			Division i Null ,;
			IdCliente i,;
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
			MontoBruto Y,; 
			NumeroSAP C(18); 
			)

		Res1 = This.Global.GetResource()
		Res1.SetReqFormats("DS.ADO")
		Res1.AddCursor ("CurCtaCteCli", "CtaCteCliente")

		* Crea el cursor para los documentos a cancelar
		Create Cursor CurCtaCteCancelCli ( 	;
			IdNro i,;
			FhCancel d Null,;
			idtipocompCancel i,;
			idbcompCancel i,;
			idmovCancel i,;
			MontoCancel Y,;
			TS c(24);
			)


		Res1.AddCursor ("CurCtaCteCancelCli", "CtaCteCliCancel")
		cXml1 = Res1.Save()

		
		If Used ('CurCtaCteCli') 
			Use In CurCtaCteCli 
		EndIF
		If Used ('CurCtaCteCancelCli')
			Use In CurCtaCteCancelCli
		EndIf

		Res1 = Null

		Return cXml1

	Endfunc


	*--Sebas 16/08/2005
	
	*=====================================================================================================
	Function i_listarxSecuencia  (lnTipoDoc,lnnrocc,lnNroComp)
	*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarDocIntCli",lnTipoDoc,lnnrocc, lnNroComp)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	
	*=====================================================================================================
	Function i_listarCtaCte  (lnIdCli,FhDesde,FhHasta , lnIdEmpresa , lnIdRegion )
	*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarex("ListarCtaCteCli",lnIdCli,FhDesde,FhHasta , lnIdEmpresa , lnIdRegion)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)

	*=====================================================================================================
	Function i_ListarFacPendAprob  (FhDesde,FhHasta , lnIdEmpresa , lnIdRegion, lnIdCli, lnIdSuc, lnIdTipoComp)
	*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarex("ListarFacPendAprob",FhDesde,FhHasta , lnIdEmpresa , lnIdRegion, lnIdCli, lnIdSuc, lnIdTipoComp)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)

	*=====================================================================================================
	Function i_ListarCancel(lnIdNro)
	*=====================================================================================================
		* Devuelve una lista XML de registros
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarex("ListarCancel", lnIdNro)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	*=====================================================================================================



	*===================================================================
	*--20051007 - JJVB - Se requiere exportar Documentos Asociados + CC 
	*===================================================================
	*=====================================================================================================
	Function i_listarxSecuenciaDocAsoc  (lnTipoDoc,lnnrocc,lnNroComp)
	*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion con Doc.Asoc.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar("ListarDocIntCliDocAsoc",lnTipoDoc,lnnrocc, lnNroComp)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	
	*=====================================================================================================
	Function i_listarCtaCteDocAsoc  (lnIdCli,FhDesde,FhHasta , lnIdEmpresa , lnIdRegion )
	*=====================================================================================================
		* Devuelve una lista XML de registros por fecha de generacion con Doc.Asoc.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListarex("ListarCtaCteCliDocAsoc",lnIdCli,FhDesde,FhHasta , lnIdEmpresa , lnIdRegion)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	*=====================================================================================================	


	*====================================================================
	Function i_eliminar( lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
	*====================================================================
		* [BASE] Puede agregarsele validación en las entidades concretas 
		* (invocar a DODEFAULT despues de validar)                       
		* Elimina una entidad principal (y sus subentidades) por clave   
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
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

*!*		*===========================================================================
*!*		Function i_EliminarCancel(lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
*!*			*=======================================================================
*!*			
*!*			If This.RevertirCancelar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
*!*				This.eliminar(lnTipoDocInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
*!*			Endif
*!*			Return ''
*!*		Endfunc

*!*		*=====================================================================
*!*		Function RevertirCancelar(lnTipoDocInt,lnidBDocInt,lnidMovInt)
*!*			*=====================================================================
*!*			* Invoca al SP EliminarCancel
*!*			With This.Global.getcmd( This.dataserver, This.prefijosp)
*!*				If Not .execute('RevertirCancelar',lnTipoDocInt,lnidBDocInt,lnidMovInt)
*!*					This.err.setfrom(.err)
*!*				Endif
*!*			Endwith
*!*			Return This.IsOk
*!*		Endfunc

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


		*--Seba Para el Numero de CtaCteCli
		
		With This.CrearNuevaEnt("Contador")
			lnContador = .ObtenerNroCtaCteCli()
			If Not .IsOk
				This.err.setfrom( .err, .err.Value)
			Endif
		Endwith

		Return Iif(This.IsOk, lnContador, Null)
	Endfunc

	*- 22/04/2006 EM Quito este método porque si lo llegan a usar se rompe todo porque toma 
	*- el Contador de la Cuenta Corriente de Proveedor 
*!*		*===================================================================
*!*		Function ObtenerIdInternoNA(lnCantidad)
*!*		*===================================================================
*!*			Local lnContador

*!*			With This.CrearNuevaEnt("Contador")
*!*				lnContador = .ObtenerNroCtaCteNA(lnCantidad)
*!*				If Not .IsOk
*!*					This.err.setfrom( .err, .err.Value)
*!*				Endif
*!*			Endwith

*!*			Return Iif(This.IsOk, lnContador, Null)
*!*		Endfunc

	*- 22/04/2006 EM Nuevo Servicio para obtener lotes de Contadores de 
	*- Cuenta Corriente de Clientes 
	*===================================================================
	Function ObtenerNroCtaCteCli(lnCantidad) 
	*===================================================================
		Local lnContador

		With This.CrearNuevaEnt("Contador")
			lnContador = .ObtenerNroCtaCteCli(lnCantidad) 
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
			With This.Res.GetRs("CtaCteCliCancel")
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
		
		
		
		*--Seba Para insercion en la tabla Cuenta Cta de Facturas
		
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
	*--Sebas 03/08
	
		Local loRs As adodb.recordset
		Local lcRet
		Local lcOldMark    
		Local lcOldSetDate 
		
		*-- 06/11/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	   * Set Date to french  && Formato dd/mm/aa
	   Set Date YMD

		loRs = This.Res.GetRs(This.NomTabla)
		If This.IsOk And loRs.RecordCount > 0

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

		Set Mark TO &lcOldMark.
	    Set Date to &lcOldSetDate.

		Return Iif(This.IsOk,lcRet,Null)

	Endfunc
	*===================================================================

	*===================================================================
	Function i_RevertirCancelar(lcXml) 
		Return this.RevertirCancelar(lcXml) 
	EndFunc
	*===================================================================

	*===================================================================
	Function RevertirCancelar(lcXml) 
	*===================================================================
		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		* This.NomTabla = 'FacComprobaTerModificar' 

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
				lcRet =	This.ProcEjecutarRet("RevertirCancelar", loRs.Fields("IdTipoComp").Value,; 
																loRs.Fields("Idb").Value,; 
																loRs.Fields("IdFac").Value,; 
																loRs.Fields("ImpRecibido").Value; 
																) 
				If Not This.IsOk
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

	*===================================================================
	Function i_AnularComp(lnIdTipoCompInt, lnIdbCompInt, lnIdMovInt) 
	*===================================================================
		Return This.ProcEjecutarRet( "AnularComp", lnIdTipoCompInt, lnIdbCompInt, lnIdMovInt) 
	EndFunc

	*===================================================================
	Function SAPInsertar( lcXml, lcOrigen)
	*===================================================================
	*!* Creado 19/09/2006 Log de errores de proceso
		Local loRs As adodb.recordset
		Local lcRet
		Local LCOLDMARK, LCOLDSETDATE

		*-- 06/11/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    *Set Date to french  && Formato dd/mm/aa
	    Set Date YMD		 && Formato YYYY/mm/DD
		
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
						If This.err.value = 2 && Registro Existente
							*This.err.Reset
							This.Err.SetFrom( This.Err, This.err.value )
							With This.CrearNuevaEnt('SAPCtaCte') 
								.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
														"El numero de SAP ya existe en CtaCteCliente", "D", lcOrigen, ;
														null,null,null,null,36) 
								If Not .IsOk
									This.Err.SetFrom( .Err )
									Exit
								Endif
							EndWith
						Else 
							With This.CrearNuevaEnt('SAPCtaCte') 
								.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
														"Función = CtaCteCliente.SAPInsertar \ " + This.err.Msg, ;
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
			Endif
		EndIf

		loRs = Null

		Set Mark TO &lcOldMark.
	    Set Date to &lcOldSetDate.

		Return Iif(This.IsOk, lcRet, Null)

	Endfunc

EndDefine 

**************************************************************************************
Define Class CtaCteCliente As cwrapper OlePublic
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
*!*		*===================================================================
*!*		Function EliminarCancel(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.RetornarResultado( @lcXmlErr, ;
*!*				iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
*!*				this.BizEnt.i_EliminarCancel(lnIdTipoCompInt,lnidBDocInt,lnidMovInt,ldFhAnulacion);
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
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnId)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_leercompleto(lnId);
			))
	Endfunc
	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_NuevoCompleto();
			))
	Endfunc
	
	*===================================================================
	*--Seba
	*===================================================================
	Function listarxSecuencia(lcXmlErr,lcTerminal,lcReqFormats,lnTipoDoc,lnnrocc,lnNroComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_listarxSecuencia(lnTipoDoc,lnnrocc,lnNroComp);
			))
	Endfunc
	*===================================================================
	Function ListarCtaCte (lcXmlErr,lcTerminal,lcReqFormats,lnIdCli ,ldFhDesde, ldFhHasta, lnIdEmpresa , lnIdRegion )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_ListarCtaCte (lnIdCli ,ldFhDesde, ldFhHasta , lnIdEmpresa , lnIdRegion );
			))
	Endfunc
	*===================================================================
	Function ListarCancel(lcXmlErr,lcTerminal,lcReqFormats,lnIdNro )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_ListarCancel (lnIdNro);
			))
	Endfunc
	*===================================================================

	*===================================================================
	*--20051007 - JJVB - Se requiere exportar Documentos Asociados + CC 
	*===================================================================
	Function listarxSecuenciaDocAsoc (lcXmlErr,lcTerminal,lcReqFormats,lnTipoDoc,lnnrocc,lnNroComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_listarxSecuenciaDocAsoc(lnTipoDoc,lnnrocc,lnNroComp);
			))
	Endfunc
	*===================================================================
	Function ListarCtaCteDocAsoc (lcXmlErr,lcTerminal,lcReqFormats,lnIdCli ,ldFhDesde, ldFhHasta, lnIdEmpresa , lnIdRegion )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_ListarCtaCteDocAsoc (lnIdCli ,ldFhDesde, ldFhHasta , lnIdEmpresa , lnIdRegion );
			))
	Endfunc

	*===================================================================
	*--20060103 - JJVB - Obtener listado de Facturas Pendientes de Aprob
	*===================================================================
	Function ListarFacPendAprob (lcXmlErr,lcTerminal,lcReqFormats,ldFhDesde, ldFhHasta, lnIdEmpresa , lnIdRegion, lnIdCli , lnIdSuc, lnIdTipoComp  )
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				this.BizEnt.i_ListarFacPendAprob (ldFhDesde, ldFhHasta , lnIdEmpresa , lnIdRegion, lnIdCli, lnIdSuc, lnIdTipoComp );
			))
	Endfunc

	*===================================================================
	Function RevertirCancelar(lcXmlErr,lcTerminal,lcReqFormats,lcXml) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_RevertirCancelar(lcXml); 
			))
	Endfunc
	*===================================================================
	*===================================================================
	Function AnularComp(lcXmlErr,lcTerminal,lcReqFormats,lnIdTipoCompInt, lnIdbCompInt, lnIdMovInt) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_AnularComp(lnIdTipoCompInt, lnIdbCompInt, lnIdMovInt); 
			))
	Endfunc
	*===================================================================

Enddefine

