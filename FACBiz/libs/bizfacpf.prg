* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizFacPF As BizFACCabValorizacion
	**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "FacPF"
	DataServer = "FAC"
	PrefijoSp  = "FACPF_"
	CampoIdInterno = 'IdMovFP'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFacFP_"
	UsaManliba = .T.

	IdTipoComp = TIPOCOMP_FACPF

	Protected Idb

	ForzarSubEnt = "FACPFPR,FACPFTotal"

	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "FACPFPR"
	NomSubEnt[2] = "FACPFTotal"

	*===================================================================
	Function i_Insertar(lcXml, lcpais, llEliminarPartes )
		*===================================================================
		*override

		* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lcNumero, lcXmlPartes, lnMoneda, lnValorConv, lcEsMonedaBase
		Local lnIdEmpresa, lnIdRegion, lnIdb
		Local lcEsFaena, lcEntidadSGL
		Local lcResult 
		* Fin Agregado

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf

		* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			With This.Res.GetRs(This.NomTabla)
				If .RecordCount > 0
					lnIdEmpresa 	= .Fields("IdEmpresa").Value
					lnIdRegion		= .Fields("IdRegion").Value
					lcEsFaena		= .Fields("EsFaena").Value
					lnIdb			= .Fields("Idb").Value
				Endif
			Endwith
		Endif
		* Fin Agregado

		* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			This.TraerMonedas(@lnMoneda, @lnValorConv, @lcEsMonedaBase )
		Endif

		If This.IsOk
			With This.SubEnt[1]
				lcXmlPartes = .GenerarXMLPartes("Partes")
				If Not .IsOk
					This.Err.SetFrom(.Err)
				Endif
			Endwith
		Endif

		If This.IsOk
			lcEntidadSGL = Iif(lcEsFaena = "S", "RecepFaena", "RecepProv")
			This.InvocarOtraApp( This.Res, "SGL", lcEntidadSGL, "TraerValorizacionxFac", lcXmlPartes, "Partes", lcEsMonedaBase, lnIdEmpresa, lnIdRegion)
			If This.IsOk
				This.SubEnt[2].EliminarCantidadCero()
			Endif
		Endif

		*-- valida
		If This.IsOk
			This.Validar(beTipoValInse, lcpais, lnIdb)
		Endif

		If This.IsOk
			With This.SubEnt[2] && Totales Empresa
				If Not .CalcularTotal()
					This.Err.SetFrom( .Err )
				Endif
			Endwith
		Endif
		* Fin Agregado

		*------------------------------------------------------------------------------
		* Pablo / 18-09-2002
		* INICIO
		*------------------------------------------------------------------------------
		* Tomar los datos del IdB y el IdMovFP por que es una modificacion
		*------------------------------------------------------------------------------
		If llEliminarPartes
			Local loRes As ADODB.Recordset
			loRes = This.Res.GetRs( This.NomEntidad )
			This.Idb		= loRes.Fields( "IdB" ).Value
			This.IdInterno	= loRes.Fields( "IdMovFP" ).Value
		EndIf
		*------------------------------------------------------------------------------
		* Pablo / 18-09-2002
		* FINAL
		*------------------------------------------------------------------------------

		*------------------------------------------------------------------------------
		* Pablo / 18-09-2002
		* INICIO
		*------------------------------------------------------------------------------
		* Solo actualizar el ID interno si no es una modificacion
		*------------------------------------------------------------------------------
		*-- Para recuperar el IdInterno ...
*		If This.IsOk And !Empty(This.CampoIdInterno)
		If This.IsOk And !Empty(This.CampoIdInterno) And Not llEliminarPartes
			This.ObtieneyReemplazaIdInterno()
		Endif
		*-- prepara para guardar (insercion en temp.)
		If This.IsOk
			This.PrepGuardar( beTipoValInse)
		Endif
		*------------------------------------------------------------------------------
		* Pablo / 18-09-2002
		* FINAL
		*------------------------------------------------------------------------------

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk And This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		Endif
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			Endif
		Endif

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			* Modificado al Estandar Por Juan Pablo Rodriguez
			*			lcXml = This.Res.Save(This.NomEntidad, "*")
			lcXml = This.Res.Save(This.NomEntidad)
			* Fin Modificado
		Endif
		*-- invoca al componente transaccional y retorna
		If This.IsOk
			* Modificado al Estandar Por Juan Pablo Rodriguez
			*			lcResult = This.InvocarT("t_Insertar", lcXml)
			lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlPartes, llEliminarPartes)
			* Fin Modificado
		Endif
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		Endif

		* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			lcNumero = Padl(This.IdINTERNO,8,"0")
		Endif
		* Fin Agregado

		* Modificado al Estandar Por Juan Pablo Rodriguez
		*		Return Iif(This.IsOk, lcResult, Null)
		Return Iif(This.IsOk, lcNumero, Null)
		* Fin Modificado
	Endfunc
	*===================================================================

	*===================================================================
	Function t_Insertar(lcXml, lcXmlPartes, llEliminarPartes)
		*===================================================================
		Local lcRet , lcTagPartes 
		
		If This.IsOk
			** Cambiar el Estado en SGL
			lcTagPartes = "Partes"
			This.InvocarOtraApp( , "SGL", "Recepcion", "AsignarEstadoFac", lcXmlPartes, lcTagPartes)
		Endif

		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002
		* INICIO
		*------------------------------------------------------------------------------
		* Como al Modificar un parte se Eliminan/Insertan los registros se utiliza
		* el FLAG "llEliminarPartes" para controlar tal situacion.
		*------------------------------------------------------------------------------
		If This.IsOk
			If llEliminarPartes And This.UsaManliba
				If This.XmlToRes( lcXml )
					This.PrepararSubEnt()
				EndIf
				If This.IsOk
					This.ModificarReal( lcXml )
				Endif
				If This.IsOk
					lcRet = ""
				Endif
			Else
				lcRet = DoDefault(lcXml)
			Endif
		Endif
		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002
		* FINAL
		*------------------------------------------------------------------------------

		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002 *OVERRIDE*
		* INICIO
		*------------------------------------------------------------------------------
		* Debido a que tienen el parametro que indica si hay que borrar los partes
		* y este se ejecuta solo en una modificacion, hay que comentar esto por que
		* se hace un poco mas arriba.
		*------------------------------------------------------------------------------
		*!*			If This.IsOK
		*!*				lcRet = DoDefault(lcXml)
		*!*			EndIf
		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002
		* FINAL
		*------------------------------------------------------------------------------

		Return Iif(This.IsOk, lcRet, Null)
	Endfunc
	*===================================================================


	*===================================================================
	Function Validar(lnTipoVal, lcpais, lnIdb)
		*===================================================================
		Local lnIdConcepto
		Local loRsEmpFijo As ADODB.Recordset, loRsEmpVar As ADODB.Recordset

		loRsEmpFijo = This.Res.GetRs("TraerTotalVal")
		loRsEmpVar	= This.Res.GetRs("TraerTotalValVar")

		If This.IsOk And loRsEmpFijo.RecordCount > 0
			If loRsEmpFijo.Fields("TotalImpBase").Value = 0 Or Isnull(loRsEmpFijo.Fields("TotalImpBase").Value) then
				This.Err.SetNew( 170,'El parte no está valorizado o todos sus artículos son en comodato' )
			Endif
		Endif

		If This.IsOk
			This.GenerarCursorImpuestos( lcpais )
		Endif
		If This.IsOk
			This.GenerarCursorPercepciones( lnIdb )
		Endif

		If This.IsOk And loRsEmpVar.RecordCount > 0
			loRsEmpVar.MoveFirst
			Do While Not loRsEmpVar.Eof
				lnIdConcepto 	= loRsEmpVar.Fields("IdConcepto").Value
				If This.Es_Impuesto(lnIdConcepto)
					* Verificar si corresponde o no la percepción.
					If This.Es_Percepcion(lnIdConcepto)
						If This.NoAplicaPercep(lnIdConcepto , loRsEmpFijo.Fields("CFactSimpImp").Value, loRsEmpVar.Fields("Importe").Value)
							This.SubEnt[2].EliminarConcepto(lnIdConcepto)
						Endif
					Else
						This.SubEnt[2].EliminarConcepto(lnIdConcepto)
					Endif
				Endif
				loRsEmpVar.MoveNext
			Enddo
		Endif

		If Used("ImpItem")
			Use In ImpItem
		Endif

		If Used("Impuestos")
			Use In Impuestos
		Endif

		Return .T.
	Endfunc
	*===================================================================


	*===================================================================
	Function i_LeerCompleto(lnIdb, lnIdMovFP)
		*===================================================================
		* Verificada por JPR 09-05-2002
		Local loRs As ADODB.Recordset
		*-- Lee cabecera
		This.Leer(lnIdb,lnIdMovFP)
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])  && crea subentidad, le asocia Res, etc
				If Not .LeerN(lnIdb, lnIdMovFP)
					This.Err.SetFrom( .Err)
				Endif
			Endwith
		Endif
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[2])  && crea subentidad, le asocia Res, etc
				If Not .LeerN(This.IdTipoComp, lnIdb, lnIdMovFP)
					This.Err.SetFrom( .Err)
				Endif
			Endwith
		Endif

		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc


	*===================================================================
	Function i_NuevoCompleto()
		*===================================================================
		* Verificada por JPR 02-05-2002
		This.Nuevo()
		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt("FACPFPR")  && crea subentidad, le asocia Res, etc
				If Not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				Endif
			Endwith
		Endif
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc


	*===================================================================
	Function ModificarReal(lcMetodo)
	*===================================================================
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Modifica la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza Actualizar
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al método ACTUALIZAR de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet

		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002
		* INICIO
		*------------------------------------------------------------------------------
		* Tomar los datos del IdB y el IdMovFP para pasar como parametro al Eliminar
		*------------------------------------------------------------------------------
		If Empty( This.Idb )
			Local lnIdB, lnIdMovFP
			Local loRes As ADODB.Recordset
			loRes = This.Res.GetRs( This.NomEntidad )
			lnIdB		= loRes.Fields( "IdB" ).Value
			lnIdMovFP	= loRes.Fields( "IdMovFP" ).Value
		EndIf
		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002
		* FINAL
		*------------------------------------------------------------------------------


		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002 *OVERRIDE*
		* INICIO
		*------------------------------------------------------------------------------
		* La cabecera no debe actualizarse por que no tubo cambios
		*------------------------------------------------------------------------------
		*!*			*-- Si el parametro esta vacio asume como default el metodo INSERTAR
		*!*			If(Vartype(lcMetodo) == 'L')
		*!*				This.ProcModificar()
		*!*			Else
		*!*				*-- procesa para el objeto actual
		*!*				This.ProcEjecutar(lcMetodo, This.IdTemp)
		*!*			EndIf
		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002 *OVERRIDE*
		* FINAL
		*------------------------------------------------------------------------------

		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002 *OVERRIDE*
		* INICIO
		*------------------------------------------------------------------------------
		* Guardar las modificaciones en cada Sub-Entidad
		*------------------------------------------------------------------------------
		*!*			*-- itera invocando al método ACTUALIZAR en las Subentidades
		*!*			If This.IsOk and This.SubEntCount > 0
		*!*				For Each loSubEnt In This.SubEnt
		*!*					loSubEnt.ModificarReal("ModificarReal")
		*!*					If Not loSubEnt.IsOk
		*!*						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
		*!*						Exit
		*!*					EndIf
		*!*				Next
		*!*			EndIf
		*------------------------------------------------------------------------------
		* Pablo / 17-09-2002 *OVERRIDE*
		* FINAL
		*------------------------------------------------------------------------------

		*-- itera invocando al método ACTUALIZARREAL en las Subentidades
		If This.IsOk And This.SubEntCount > 0
			*------------------------------------------------------------------------------
			* Pablo / 17-09-2002
			* Para que no de error el SQL, borrar del ultimo al primero
			*------------------------------------------------------------------------------
			For i = This.SubEntCount To 1 Step -1
				loSubEnt = This.SubEnt[ i ]
				*------------------------------------------------------------------------------
				* Pablo / 17-09-2002
				* Llamar primero a EliminarReal() y luego a InsertarReal()
				*------------------------------------------------------------------------------
				If This.IsOk
					If loSubEnt.PrepararSubEnt()
						loSubEnt.EliminarReal( This.IdTipoComp, lnIdB, lnIdMovFP )
					EndIf
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value )
					Else
						loSubEnt.InsertarReal( "InsertarReal" )
					EndIf
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value )
					EndIf
				EndIf
				* Que sufra una muerte limpia ...
				loSubEnt.Release()
				loSubEnt = Null
			Next
		Endif

		Return Iif(This.IsOk, '', Null)
	Endfunc



	*===================================================================
	Function Nuevo()
		*===================================================================
		* Verificada por JPR 02-05-2002
		Local ldFechaSvr

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraApp( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.ProcLeer( , Null, Null) then
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla)
				.AddNew	  && agrega registro en blanco
				.Fields("Estado").Value = "P"
				.Fields("FhGeneracion").Value = ldFechaSvr
				.Fields("Responsable").Value	= This.Global.Usuario
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		Endif
		Return This.IsOk
	Endfunc

	*===================================================================
	Function ObtenerIdInterno()
		*===================================================================
		* Verificada por JPR 02-05-2002
		Local loRs As ADODB.Recordset
		loRs = This.Res.GetRs(This.NomEntidad)

		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de FACdContPF
				This.Idb = loRs.Fields("Idb").Value
				This.IdINTERNO = .ObtenerIdMovFP(This.Idb)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			Endif
		Endwith

		Return This.IsOk
	Endfunc

	*===================================================================
	Function MarcarPendiente(lnIdb, lnIdMovFP)
		*===================================================================
		Return This.CambiarEstadoPend(lnIdb, lnIdMovFP, ESTADO_PF_PENDIENTE)
	Endfunc


	*===================================================================
	Function MarcarAsociada(lnIdb, lnIdMovFP, lcTS)
		*===================================================================
		Return This.CambiarEstado(lnIdb, lnIdMovFP, lcTS, ESTADO_PF_ASOCIADA)
	Endfunc

	*===================================================================
	Function MarcarAnulada(lnIdb, lnIdMovFP, lcTS)
		*===================================================================
		* Verificada por JPR 02-05-2002
		Return This.CambiarEstado(lnIdb, lnIdMovFP, lcTS, ESTADO_PF_ANULADA)
	Endfunc


	*===================================================================
	Function CambiarEstado(lnIdb, lnIdMovFP, lcTS, lcEstado)
		*===================================================================
		* Verificada por JPR 02-05-2002
		If Not This.ProcEjecutar( "CambiarEstado", lnIdb, lnIdMovFP, lcTS, lcEstado)
			This.Err.SetNew( 171,'No se pudo actualizar el estado de la Factura Pro-Forma' )
		Endif
		Return This.IsOk
	Endfunc

	*===================================================================
	Function CambiarEstadoPend(lnIdb, lnIdMovFP, lcEstado)
		*===================================================================
		* Verificada por JPR 02-05-2002
		If Not This.ProcEjecutar( "CambiarEstadoPend", lnIdb, lnIdMovFP, lcEstado)
			This.Err.SetNew( 172,'No se pudo actualizar el estado de la Factura Pro-Forma' )
		Endif
		Return This.IsOk
	Endfunc

	*===================================================================
	Function ObtenerXMLPartes(lcNombreCursor, lnIdb, lnIdMovFP)
		*===================================================================
		* Verificada por JPR 02-05-2002
		Local lcXml
		With This.CrearSubEnt(This.NomSubEnt[1])  && FACPFPR
			If Not .LeerN(lnIdb, lnIdMovFP)
				This.Err.SetFrom( .Err)
			Endif
			If .IsOk
				lcXml = .GenerarXMLPartes(lcNombreCursor)
				If Not .IsOk
					This.Err.SetFrom( .Err)
				Endif
			Endif
		Endwith
		Return Iif(This.IsOk, lcXml, Null)
	Endfunc


	*===================================================================
	Function i_Anular(lnIdb, lnIdMovFP, lcTS)
		*===================================================================
		* Verificada por JPR 02-05-2002
		Local lcXmlPartes, lcXmlTagPartes , lcTagPartes 
		

		lcTagPartes = "Partes"
		lcXmlPartes = This.ObtenerXMLPartes(lcTagPartes, lnIdb, lnIdMovFP)

		If This.IsOk
			Return This.InvocarT( "t_Anular", lnIdb, lnIdMovFP, lcTS, lcXmlPartes, lcTagPartes)
		Else
			Return Null
		Endif

	Endfunc


	*===================================================================
	Function t_Anular(lnIdb, lnIdMovFP, lcTS, lcXmlPartes, lcTagXmlPartes)
		*===================================================================
		* Verificada por JPR 02-05-2002
		*-- Anula la Proforma
		This.MarcarAnulada(lnIdb, lnIdMovFP, lcTS)

		*-- Cambia Estado a los Partes de la FACPF
		* Método: SGL.Recepcion.AnularEstadoFac(Xml, TagXml)
		* XML: <Idb, IdMov, Ts>
		If This.IsOk
			This.InvocarOtraApp( , "SGL", "Recepcion", "AnularEstadoFac", lcXmlPartes, lcTagXmlPartes)
		Endif

		Return Iif(This.IsOk, '', Null)
	Endfunc


	*===================================================================
	Function i_TraerDatosSGL(lcXml, lnMoneda, lcpais, lnIdEmpresa, lnIdRegion, lnIdb, lcEsFaena)
		*===================================================================
		*override
		Local lcNumero, lcXmlPartes, lnMoneda, lnValorConv, lcEsMonedaBase
		Local lcEsFaena, lcEntidadSGL
		Local loRs As ADODB.Recordset

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			If lnMoneda = This.ObtenerMonedaBase()
				lcEsMonedaBase = "S"
			Else
				lcEsMonedaBase = "N"
			Endif

			With This.SubEnt[1]
				lcXmlPartes = .GenerarXMLPartes("Partes")
				If Not .IsOk
					This.Err.SetFrom(.Err)
				Endif
			Endwith
		Endif

		If This.IsOk
			lcEntidadSGL = Iif(lcEsFaena = "S", "RecepFaena", "RecepProv")
			This.InvocarOtraApp( This.Res, "SGL", lcEntidadSGL, "TraerValorizacionxFac", lcXmlPartes, "Partes", lcEsMonedaBase, lnIdEmpresa, lnIdRegion)
			If This.IsOk
				This.SubEnt[2].EliminarCantidadCero()
			Endif
		Endif

		*-- valida
		If This.IsOk
			This.Validar(beTipoValInse, lcpais, lnIdb)
		Endif

		If This.IsOk
			With This.SubEnt[2] && Totales Empresa
				If Not .CalcularTotal()
					This.Err.SetFrom( .Err )
				Endif
			Endwith
		Endif
		* Fin Agregado

		If This.IsOk
			loRs = This.Res.GetRs("TraerxArtVal")
			If loRs.RecordCount > 0
				loRs.UpdateBatch
			Endif
			loRs = This.Res.GetRs("TraerxArtValVar")
			If loRs.RecordCount > 0
				loRs.UpdateBatch
			Endif
			loRs = This.Res.GetRs("TraerTotalVal")
			If loRs.RecordCount > 0
				loRs.UpdateBatch
			Endif
			loRs = This.Res.GetRs("TraerTotalValVar")
			If loRs.RecordCount > 0
				loRs.UpdateBatch
			Endif

		Endif

		loRs = Null

		Return Iif(This.IsOk, This.Res.Save("TraerxArtVal" + "," + "TraerxArtValVar" + "," + "TraerTotalVal" + "," + "TraerTotalValVar"), Null)
	Endfunc


	*===================================================================
	Function i_ListarConceptos(lnIdb,lnIdMovFP,lnId,lnIdint)
		*===================================================================
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarConceptos",lnIdb,lnIdMovFP,lnId,lnIdint)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarXCod(lnSecuencia1,lnSecuencia2,lnEmpresa,lnRegion, lcEsFaena)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXCod",lnSecuencia1,lnSecuencia2,lnEmpresa,lnRegion, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarXFechaGen(lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion, lcEsFaena)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXFechaGen",lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarXOC(lnOrden, lnEmpresa, lnRegion, lcEsFaena)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXOC",lnOrden, lnEmpresa, lnRegion, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarXCCFechaGen(lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion, lcEsFaena)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXCCFechaGen",lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarxEstadoFecha(lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion, lcEsFaena)
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxEstadoFecha",lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarXProvDivFhGen(lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv, lcEsFaena)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXProvDivFhGen",lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv, lcEsFaena)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_modificarestado(lnIdb,lnIdMovFP, lcTS)
		*===================================================================
		If Not This.ProcEjecutar( "ModificarEstado", lnIdb,lnIdMovFP, lcTS)
			This.Err.SetNew( 173, 'No se pudo cambiar el estado del comprobante')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc
	*===================================================================
	Function i_ListarxPr(IdbPr, IdMovPr)
		*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar( "ListarxPr", IdbPr, IdMovPr)
			Return This.Res.Save()
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

Enddefine



**************************************************************************************
Define Class FacPF As CWrapper OlePublic
	**************************************************************************************
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Listar();
			))
	Endfunc
	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Leer(lnId);
			))
	Endfunc
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb, lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_LeerCompleto(lnIdb, lnIdMov);
			))
	Endfunc
	*===================================================================
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Nuevo();
			))
	Endfunc
	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_NuevoCompleto();
			))
	Endfunc
	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lcpais, llEliminarPartes)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Insertar(lcXml, lcpais, llEliminarPartes);
			))
	Endfunc
	*!*		*===================================================================
	*!*		Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lcPais)
	*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*!*			Return This.RetornarResultado( @lcXmlErr, ;
	*!*				Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
	*!*					This.BizEnt.i_Modificar(lcXml);
	*!*				))
	*!*		EndFunc
	*===================================================================
	Function Anular(lcXmlErr,lcTerminal,lcReqFormats,Idb,IdMovFP,lcTS)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Anular(Idb,IdMovFP,lcTS);
			))
	Endfunc
	*===================================================================
	Function TraerDatosSGL(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lnMoneda, lcpais, lnIdEmpresa, lnIdRegion, lnIdb, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_TraerDatosSGL(lcXml, lnMoneda, lcpais, lnIdEmpresa, lnIdRegion, lnIdb, lcEsFaena);
			))
	Endfunc


	*===================================================================
	Function ListarConceptos(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovFP,lnId,lnIdint)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarConceptos(lnIdb,lnIdMovFP,lnId,lnIdint);
			))
	Endfunc
	*===================================================================
	Function ListarXCod(lcXmlErr,lcTerminal,lcReqFormats,lnSecuencia1,lnSecuencia2,lnEmpresa,lnRegion,lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarXCod(lnSecuencia1,lnSecuencia2,lnEmpresa,lnRegion,lcEsFaena);
			))
	Endfunc
	*===================================================================
	Function ListarXFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarXFechaGen(lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion, lcEsFaena);
			))
	Endfunc
	*===================================================================
	Function ListarXOC(lcXmlErr,lcTerminal,lcReqFormats,lnOrden, lnEmpresa, lnRegion, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarXOC(lnOrden, lnEmpresa, lnRegion, lcEsFaena);
			))
	Endfunc
	*===================================================================
	Function ListarXCCFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarXCCFechaGen(lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion, lcEsFaena);
			))
	Endfunc
	*===================================================================
	Function ListarxEstadoFecha(lcXmlErr,lcTerminal,lcReqFormats,lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_ListarxEstadoFecha(lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion, lcEsFaena);
			))
	Endfunc
	*===================================================================
	Function ListarXProvDivFhGen(lcXmlErr,lcTerminal,lcReqFormats, lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv, lcEsFaena)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarXProvDivFhGen(lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv, lcEsFaena);
			))
	Endfunc
	*===================================================================
	*===================================================================
	Function ModificarEstado(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovFP, lcTS)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			this.BizEnt.i_modificarestado(lnIdb,lnIdMovFP, lcTS);
			))
	Endfunc
	*===================================================================
	*===================================================================
	Function ListarxPr(lcXmlErr,lcTerminal,lcReqFormats, IdbPr, IdMovPr)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarxPr(IdbPr, IdMovPr);
			))
	Endfunc
	*===================================================================

Enddefine
