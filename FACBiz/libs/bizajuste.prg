#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizFacAjuste as BizFACCabValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	nomentidad = "Ajuste"
	dataserver = "FAC"			&& apunta a FAC
	prefijosp  = "FACAjuste_"
	CampoIdInterno = 'IdMovAj'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFacAjuste_"
	UsaManliba = .T.

	Protected EstadoBP
	IdTipoComp = TIPOCOMP_AJUSTE_BP
	
	ForzarSubEnt = "AjusteTotal,AjusteTotProv,AjusteMotivos,AjusteSug"
	
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[4]
	NomSubEnt[1] = "AjusteTotal"
	NomSubEnt[2] = "AjusteTotProv"	
	NomSubEnt[3] = "AjusteMotivos"
	NomSubEnt[4] = "AjusteSug"
	

	*===================================================================
	Function i_LeerCompleto( lnIdb,lnIdMovAj)
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera

		This.Leer(lnIdb,lnIdMovAj)
		*-- Lee Detalle

		If This.IsOk
			With This.CrearSubEnt('AjusteTotal')
				If not .LeerN(This.IdTipoComp, lnIdb,lnIdMovAj)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		
		If This.IsOk
			With This.CrearSubEnt('AjusteTotProv')
				If not .LeerN(This.IdTipoComp, lnIdb,lnIdMovAj)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		
		If This.IsOk	
			With This.CrearSubEnt( 'AjusteMotivos')
				If not .LeerN( lnIdb,lnIdMovAj)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		If This.IsOk	
			With This.CrearSubEnt('AjusteSug')
				If not .LeerN(lnIdb,lnIdMovAj)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc
	
	
	*===================================================================
	Function i_LeerxFac(lnIdbFactProv,lnIdMovFactProv)
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("LeerXFac",lnIdbFactProv,lnIdMovFactProv)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
		

	Endfunc

	*===================================================================

	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()

		If This.IsOk
			With This.CrearSubEnt('AjusteTotal')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		If This.IsOk
			With This.CrearSubEnt('AjusteTotProv')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf		
		If This.IsOk
			With This.CrearSubEnt('AjusteMotivos')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		If This.IsOk	
			With This.CrearSubEnt('AjusteSug')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc


	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lors As adodb.recordset
		
		lors = This.res.getrs(This.nomentidad)

		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de MovP
				This.Idb		= lors.Fields("Idb").Value
				This.IdInterno 	= .ObtenerIdMovAj(This.Idb)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			Endif	
		EndWith			
		
		loRs = null
		
		Return This.isOk
	EndFunc


	*===================================================================
	Function InsertarTmp()
	*===================================================================
	* override
		Local loSubEnt
		*-- Itera invocando al mismo método en las Subentidades
		If This.IsOk
			If This.SubEntCount > 0
				For Each loSubEnt In This.SubEnt
					loSubEnt.InsertarTmpSubEnt(This.IdTipoComp, This.Idb, This.IdInterno)
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				Next
			EndIf
		EndIf
		loSubEnt = Null
		Return .T.
	Endfunc
	*===================================================================

	*===================================================================
	Function i_Insertar(lcXml, lcTipoAjuste, lcEstadoBP, lcPais, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp) 
	*===================================================================	
	*override

* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lcNumero, lnIdb, lnIdMov, lnIdMovA , lnMoneda, lnValorConv
		Local lcEsMonedaBase, lcEstadoBP
		Local ldFechaSvr, llCeroDebito
		Local loEntBP
*		Local lnIdTempDescOc, lnIdTempDtoCaja, lnIdTempDescarga, lnIdTempDebito
		Local lcXmlCtaCte, lcXmlAsiento
*		Local lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga, lcXmlDebito
*		Local lcNDXml
		Local llDebitoAjuste
		Local lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, lnIdTempND 
		Local lcXmlRet , lcResult

*		lcNDXml = ""
* Fin Agregado

		lcXmlRet = ""

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			With This.Res.GetRs(This.NomTabla)
				* Si el estado es pendiente de confirmación, hay que modificar la cabecera
				* en lugar de insertarla. Para eso se asigna al This.IdInterno el valor
				* de la cabecera del ajuste. De esta manera no intenta obtener otro IdInterno
				If lcEstadoBP = ESTADO_BP_PENDIENTECONF
					This.Idb		= .Fields("Idb").Value
					This.IdInterno 	= .Fields("IdMovAj").Value
					ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
					.Fields("FhGeneracion").Value	= ldFechaSvr
					.Fields("Responsable").Value	= This.Global.Usuario
				Endif
				lnIdMovA	= .Fields("IdMovFactProv").Value				
				lnIdb		= .Fields("IdbFactProv").Value
				lnIdMov		= .Fields("IdMovFactProv").Value
			EndWith
		EndIf
* Fin Agregado
		*-- valida
		If This.IsOk 
			This.Validar(beTipoValInse)
		EndIf 
		*-- Para recuperar el IdInterno ...

		If This.IsOk And !Empty(This.CampoIdInterno)		
* Modificado al Estandar Por Juan Pablo Rodriguez					
*			This.ObtieneyReemplazaIdInterno()
			If lcEstadoBP == ESTADO_BP_PENDIENTEAJUSTE
				This.ObtieneyReemplazaIdInterno()
			Else && ESTADO_BP_PENDIENTECONF
				This.AsignaId( This.IdInterno, Alltrim(This.CampoIdInterno))
			Endif
* Fin Modificado	
		Endif
				
	*-- prepara para guardar (insercion en temp.)
		If This.IsOk and lcTipoAjuste = TIPO_AJUSTE_CANTIDAD
			This.PrepGuardar( beTipoValInse)
		EndIf 

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			loEntBP = This.CrearNuevaEnt("FacProvS", This.Res)
			If Not loEntBP.IsOk
				This.Err.SetFrom( .Err, .Err.Value )
			EndIf
*!*				loEntBP.PrepararSubEnt()
*!*				If Not loEntBP.IsOk
*!*					This.Err.SetFrom( .Err, .Err.Value )
*!*				EndIf
		EndIf
		If This.IsOk
			If lcTipoAjuste == TIPO_AJUSTE_CANTIDAD
				If Not loEntBP.Leer(lnIdb, lnIdMov)
					This.Err.SetFrom( loEntBP.Err, loEntBP.Err.Value )
				EndIf			
			Else && lcTipoAjuste == TIPO_AJUSTE_TOTALES
				If Not loEntBP.LeerCompleto(lnIdb, lnIdMov)
					This.Err.SetFrom( loEntBP.Err, loEntBP.Err.Value )
				EndIf			
			EndIf
		EndIf
		If This.IsOk
			loEntBP.TraerMonedas(@lnMoneda, @lnValorConv, @lcEsMonedaBase)
			If Not loEntBP.IsOK
				This.Err.SetFrom( loEntBP.Err, loEntBP.Err.Value )
			EndIf
		Endif

		If This.IsOk		
			With This.Subent[1]	&& Totales Empresa
				If .IsOk
					If lcTipoAjuste = TIPO_AJUSTE_TOTALES
						.ProrrateoImportes(lnIdb, lnIdMov, ;
									"TraerTotalVal", "TraerTotalValVar",;
									"TraerxArtVal", "TraerxArtValVar") && Articulos Empresa
						If Not .IsOk 
							This.Err.SetFrom( .err, .err.value )
						EndIf
					Endif
				Endif
				If .IsOk
					.CotizaraBase(lnValorConv)
					If Not .IsOk 
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndIf
				If .IsOk
					If Not .CalcularTotal()
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndIf
			EndWith
		EndIf
		If This.IsOk
			With This.Subent[2]	&& Totales Proveedor
				If .IsOk
					llCeroDebito = .Es_Cero()
					If Not .IsOk 
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif				
				If .IsOk And Not llCeroDebito
					.CotizaraBase(lnValorConv)
					If Not .IsOk 
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif
				If .IsOk And Not llCeroDebito
					If Not .CalcularTotal()
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndIf
			EndWith
		EndIf

		If This.IsOk 
			With This.Subent[4]	&& Ajuste Sugerencias
				If lcTipoAjuste = TIPO_AJUSTE_TOTALES 
					.ProcesarSugerencias = .F.
				Else && lcTipoAjuste = TIPO_AJUSTE_CANTIDAD
					.ProcesarSugerencias = .T.
				EndIf
			EndWith
		EndIf

		If This.IsOk And lcTipoAjuste = TIPO_AJUSTE_TOTALES 
* Removido 30-10-2002 
*!*				This.CrearCursorNotasDebitoXML()
*!*				This.InsertarEnNotasDebitoXML( TIPOCOMP_AJUSTE_BP, This.IdB, This.IdInterno, "" )
* Fin Removido 30-10-2002 
			If This.IsOk And Not llCeroDebito
				llDebitoAjuste = .T.
			Else
				llDebitoAjuste = .F.
			EndIf
			If This.IsOk 
				This.GenerarCursorImpuestos( lcPais )
			EndIf
			If This.IsOk
*!*				Cargo el idInterno de la entidad factura con el idMov
*!*				de la factura para el asiento contable.
				loEntBP.IdInterno = lnIdMov
				loEntBP.BPCorrectoPreparar(lnIdb, lnIdMov, ;
								@lnIdTempND, @lcXmlND, @lcXmlCtaCteND, @lcXmlAsientoND, ;
								@lcXmlCtaCte, @lcXmlAsiento, llDebitoAjuste)
										
				If Not loEntBP.IsOk
					This.Err.SetFrom( loEntBP.err, loEntBP.err.value )
				EndIf
			EndIf
* Removido 30-10-2002 
*!*				If This.IsOk
*!*					lcNDXml = This.GenerarXMLNotasDebito()
*!*				EndIf
* Fin Removido 30-10-2002 
		EndIf
* Fin Agregado

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 
		*-- Solo si esta grabando en tablas temporales ...

		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...

			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf
		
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
		EndIf
		*-- invoca al componente transaccional y retorna
		If This.IsOk
* Modificado al Estandar Por Juan Pablo Rodriguez					
*			lcResult = This.InvocarT("t_Insertar", lcXml)

			lcResult = This.InvocarT("t_Insertar", lcXml, lcEstadoBP, lcTipoAjuste, ;
						lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, lcXmlCtaCte, lcXmlAsiento, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
* Fin Modificado						
		EndIf
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.UsaManliba 		
			If lcTipoAjuste = TIPO_AJUSTE_TOTALES 
				
				
				*--25/11 Corregido-detectado en event log
				
				If Type("loEntBP") = "O"
					loEntBP.BPCorrectoEliminarTMP(lnIdTempND)
					If Not loEntBP.IsOk
						This.Err.SetFrom( loEntBP.err, loEntBP.err.value )
					EndIf
				Endif
	
			EndIf
		EndIf
* Fin Agregado

* Removido 30-10-2002 
*--------------------------------------------------------------------
* Pablo van Diest / 21-06-2002
* Ahora, cuando es un ajuste por cantidad tiene que devolver los numeros
* de las sugerencias en lugar del numero del Ajuste
*--------------------------------------------------------------------
* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOK
			If lcTipoAjuste = TIPO_AJUSTE_CANTIDAD
				With This.Res.GetRs( "AjusteSug" )
					If .RecordCount > 0
						.UpdateBatch()
					EndIf
				EndWith
				lcXmlRet = This.Res.Save( "AjusteSug" )
			Else
				lcXmlRet = This.InsertarEnNotas(lcResult, TIPOCOMP_AJUSTE_BP, This.IdB, This.IdInterno, '') 
			EndIf
		EndIf
*		StrToFile( lcNumero, "C:\AjusteSug_" + lcTipoAjuste + ".xml" )
* Fin Agregado
* Fin Removido 30-10-2002 

*!*			If This.IsOk
*!*				lcXmlRet = This.InsertarEnNotas(lcResult, TIPOCOMP_AJUSTE_BP, This.IdB, This.IdInterno, '') 
*!*			EndIf

		If Used("Impuestos")
			USE IN Impuestos
		EndIf
		
*		lcXmlDescOc 	= Null
*		lcXmlDtoCaja	= Null
*		lcXmlDescarga	= Null
		lcXmlCtaCte 	= Null
		lcXmlAsiento 	= Null
*		lcXmlDebito		= Null
*		lcNDXml			= Null
		loEntBP			= Null
		lcXmlND			= Null
		lcXmlAsientoND	= Null

* Modificado al Estandar Por Juan Pablo Rodriguez
		* Return Iif(This.IsOk, lcNumero, Null)		
		Return Iif(This.IsOk, lcXmlRet, Null)		
* Fin Modificado		
	EndFunc

	*===================================================================
	Function t_Insertar(lcXml, lcEstadoBP, lcTipoAjuste, ;
						lnIdTempND,	lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ;
						lcXmlCtaCte, lcXmlAsiento, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: Loresctactend
	*===================================================================
		Local lnIdb, lnIdMovP, lcTs, ldFhImpContable
		Local loEntBP, lcRet
		Local lcXmlRet, loResCtaCte, lcXmlCtaCteNew, lcXmlNDNew, lcXmlCtaCteNDNew, ;
				loResND, loResCtaCteND
		Local Loresctactend

		This.EstadoBP = lcEstadoBP

		lcRet 		= Null
		lcXmlRet 	= 	'' 

		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		If This.IsOk And This.EstadoBP <> ESTADO_BP_CORRECTOAJUSTE

			loEntBP = This.CrearNuevaEnt('FacProvS')
			If Not loEntBP.IsOk
				This.Err.SetFrom( loEntBP.Err, loEntBP.Err.value )
			EndIf
*!*				loEntBP.PrepararSubEnt()
*!*				If Not loEntBP.IsOk
*!*					This.Err.SetFrom( .Err, .Err.Value )
*!*				EndIf

			If This.IsOk
				With This.Res.GetRs(This.NomTabla)
					If .RecordCount > 0
						.MoveFirst
						lnIdb 			= .Fields("IdbFactProv").Value 
						lnIdMovP 		= .Fields("IdMovFactProv").Value 
						lcTs			= .Fields("TS").Value 
						ldFhImpContable = .Fields("FhImpContable").Value 
					EndIf
				EndWith
			EndIf

			If lcTipoAjuste = TIPO_AJUSTE_TOTALES 

				*-- Cambiar el Estado de la Factura
				If This.IsOk 
					loEntBP.CambiarEstadoCorrectaManual(lnIdb, lnIdMovP, lcTS, ldFhImpContable, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
					If Not loEntBP.IsOk
						This.Err.SetFrom( loEntBP.err, loEntBP.err.value )
					EndIf
				EndIf
				*-- Fin Cambiar el Estado de la Factura

				*-- Se cambia la FhVto del BP en la CtaCte para que tome la del Ajuste 
				With This.Global.Getresource()
					If Not Empty (lcXmlCtaCte)
						.ReqFormats = 'DS.ADO'
						.Load(lcXmlCtaCte)
						If Not .IsOk
							This.Err.SetFrom (.err, .err.Value)
						EndIf 
					
						loResCtaCte = .GetRs ('CtaCte')

						If loResCtaCte.RecordCount > 0 
							loResCtaCte.MoveFirst 
							Do While Not loResCtaCte.Eof
								loResCtaCte.Fields("FhVto").Value = ldFhVtoBP
								loResCtaCte.MoveNext 
							EndDo
							loResCtaCte.UpdateBatch()
						EndIf
						lcXmlCtaCteNew = .Save()
						loResCtaCte = null
					EndIf
				EndWith

				*-- Se cambia la FhVto de las ND para que tome la del Ajuste
				With This.Global.Getresource()
					If Not Empty(lcXmlND)
						.ReqFormats = 'DS.ADO'
						.Load(lcXmlND)
						If Not .IsOk
							This.Err.SetFrom (.err, .err.Value)
						EndIf 
					
						loResND = .GetRs ('FACNdNcEmp')

						If loResND.RecordCount > 0 
							loResND.MoveFirst 
							Do While Not loResND.Eof
								loResND.Fields("FhVigencia").Value = ldFhVtoBP
								loResND.MoveNext
							EndDo 
							loResND.UpdateBatch()
						EndIf
						lcXmlNDNew = .Save()
						loResND = null
					EndIf
				EndWith
			
				With This.Global.Getresource()
					If Not Empty (lcXmlCtaCteND)
						.ReqFormats = 'DS.ADO'
						.Load(lcXmlCtaCteND)
						If Not .IsOk
							This.Err.SetFrom (.err, .err.Value)
						EndIf 
					
						loResCtaCteND = .GetRs ('CtaCte')

						If loResCtaCteND.RecordCount > 0 
							loResCtaCteND.MoveFirst 
							Do While Not loResCtaCteND.Eof
								loResCtaCteND.Fields("FhVto").Value = ldFhVtoBP
								loResCtaCteND.MoveNext 
							EndDo 
							loResCtaCteND.UpdateBatch()
						EndIf
						lcXmlCtaCteNDNew = .Save()
						loResCtaCteND = null
					EndIf
				EndWith

				*-- Fin Cambio FhVtoBP 

				If This.IsOk
					lcXmlRet = loEntBP.BPCorrectoActualizar(lnIdTempND, lcXmlNDNew, ;
											lcXmlCtaCteNDNew, lcXmlAsientoND, ;
											lcXmlCtaCteNew, lcXmlAsiento)
					If Not loEntBP.IsOk
						This.Err.SetFrom( loEntBP.err, loEntBP.err.value )
					EndIf
				EndIf

			Else && lcTipoAjuste = TIPO_AJUSTE_CANTIDAD

				*-- Cambiar el Estado de la Factura
				If This.IsOk 
					loEntBP.CambiarEstadoPendienteAceptacion(lnIdb, lnIdMovP, lcTS)
					If Not loEntBP.IsOk
						This.Err.SetFrom( loEntBP.err, loEntBP.err.value )
					EndIf
				EndIf
				*-- Fin Cambiar el Estado de la Factura

			EndIf && Viene de If lcTipoAjuste = TIPO_AJUSTE_TOTALES 
		EndIf && Viene de If This.EstadoBP <> ESTADO_BP_CORRECTOAJUSTE

		*-- realiza la accion
		If This.IsOk
			*-- Según grabe en Manliba, llama a dos métodos diferentes.
			If This.UsaManliba
				lcRet = This.InsertarReal()
				If This.IsOk
					This.PostInsertarReal()
				EndIf
			Else
				lcRet = This.Insertar()
			EndIf
		EndIf 

		loEntBP = Null

* 		Return Iif(This.IsOk, lcRet, NULL)
		Return Iif(This.IsOk, lcXmlRet, NULL) 
	EndFunc
	*=================================================================

	*=================================================================
	Function InsertarReal(lcMetodo)
	*=================================================================
		Local loSubEnt, lcRet

		*-- Si el parametro esta vacio asume como default el metodo INSERTAR
		If(Vartype(lcMetodo) == 'L')
* Modificado al Estandar Por Juan Pablo Rodriguez
*			This.ProcInsertar()
			If This.EstadoBP == ESTADO_BP_PENDIENTEAJUSTE or This.EstadoBP == ESTADO_BP_CORRECTOAJUSTE
				This.ProcInsertar()
			Else && ESTADO_BP_PENDIENTECONF
				This.ProcModificar()
			Endif
		Else
			*-- procesa para el objeto actual
			This.ProcEjecutar(lcMetodo, This.IdTemp)
		EndIf
		
		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.InsertarReal("InsertarReal")
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*===================================================================
	PROTECTED Function Nuevo()
	*===================================================================	
		Local ldFechaSvr
		
		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.ProcLeer( , Null) Then
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.Fields("FhGeneracion").Value	= ldFechaSvr
*				.Fields("FhImpContable").Value	= ldFechaSvr				
				.Fields("Responsable").Value	= This.Global.Usuario
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		Return This.IsOk
	Endfunc

	*===================================================================
	Function EliminarValorizacion(lnIdb,lnIdMovAj)
	*===================================================================
		This.PrepararSubEnt()
		If This.IsOk
			With This.SubEnt[1]
*			With This.CrearSubEnt("AjusteTotal") 
				If Not .EliminarReal(This.IdTipoComp, lnIdb, lnIdMovAj)
					This.Err.SetFrom(.err, .err.value)
				Endif
			EndWith
		EndIf
		If This.IsOk
			With This.SubEnt[2]
*			With This.CrearSubEnt("AjusteTotProv") 
				If Not .EliminarReal(This.IdTipoComp, lnIdb, lnIdMovAj)
					This.Err.SetFrom(.err, .err.value)
				Endif
			EndWith
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function RechazarPendientes(lnIdbAj, lnIdMovAj)
	*===================================================================
		With This.CrearSubEnt("AjusteSug")
			If Not .RechazarPendientes(lnIdbAj, lnIdMovAj)
				This.Err.SetFrom( .err, .err.value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc

	*===================================================================	
	Function PrepararAjusteAutomatico(lnIdb, lnIdMov, lnMoneda, lnValorConv)
	*===================================================================
		Local loRsFac as adodb.recordset
		Local lnDif
		
		If This.IsOk
			This.i_NuevoCompleto()
		Endif
		
		If This.IsOk
			This.PrepararSubEnt()
		Endif
		
		If This.IsOk
			loRsFac = This.Res.GetRs("FacProvS")
			With This.Res.GetRs(This.NomTabla)
				.Fields("Idb").Value 		 	= loRsFac.Fields("Idb").Value 
				.Fields("IdbFactProv").Value 	= loRsFac.Fields("Idb").Value 				
				.Fields("IdMovFactProv").Value 	= loRsFac.Fields("IdMovP").Value
				.Fields("FhGeneracion").Value 	= loRsFac.Fields("FhGeneracion").Value
				.Fields("FhImpContable").Value 	= loRsFac.Fields("FhImpContable").Value
				.Fields("IdEmpresa").Value 		= loRsFac.Fields("IdEmpresa").Value
				.Fields("IdRegion").Value 		= loRsFac.Fields("IdRegion").Value
				.Fields("IdP").Value 			= loRsFac.Fields("IdP").Value
				.Fields("Division").Value 		= loRsFac.Fields("Division").Value
				.Fields("Responsable").Value 	= loRsFac.Fields("Responsable").Value
			EndWith
		Endif
	
		If This.IsOk
			With This.SubEnt[1] && Totales Empresa
				.CargarAjusteAutomatico()
				If Not .IsOk
					This.Err.SetFrom(.err, .err.value)
				Endif
				If .IsOk
					.ProrrateoImportes(lnIdb, lnIdMov, ;
								"TraerTotalVal", "TraerTotalValVar",;
								"TraerxArtVal", "TraerxArtValVar") && Articulos Empresa
					If Not .IsOk 
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif
				If .IsOk
					.CotizaraBase(lnValorConv)
					If Not .IsOk 
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndIf
				If .IsOk
					If Not .CalcularTotal()
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndIf
			EndWith
		Endif

		If This.isok
			This.AgregarMotivoCom("E") 
		Endif

		If This.IsOk And !Empty(This.CampoIdInterno)		
			This.ObtieneyReemplazaIdInterno()
		Endif	

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 
		*-- Solo si esta grabando en tablas temporales ...

		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...

			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		loRsFac = Null
							
		Return Iif( This.IsOk, This.Res.Save(This.NomTabla), null)
	EndFunc

	*===================================================================
	Function ActualizarAjusteAutomatico(lcXml, lnIdTemp)
	*===================================================================
		LOCAL lcRet
		This.IdTemp = lnIdTemp
	
		If This.IsOk
			lcRet = This.T_Insertar(lcXml, ESTADO_BP_CORRECTOAJUSTE )
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc
	*=================================================================

	*===================================================================	
	Function EliminarManliba(lnIdTemp)
	*===================================================================
		This.IdTemp = lnIdTemp
		If This.IsOk
			This.PrepararSubEnt()
		EndIf
		If This.IsOk
			This.EliminarTmp()
		EndIf
		
		Return This.IsOk	
	EndFunc

	*===================================================================	
	Function AgregarMotivoCom(lcTipoMotivo)
	*===================================================================
		Local lnIdMotivoCom 
				
		With This.CrearNuevaEnt("MotivosCom")
			lnIdMotivoCom = Int(Val(.TraerxTipo(lcTipoMotivo)))
			If Not .IsOk
				This.Err.SetFrom( .err, .err.value )
			EndIf
		EndWith
		
		If This.IsOk
			With This.Res.GetRs("AjusteMotivos")
				If .RecordCount = 0
					.AddNew
				EndIf
				.Fields("IdMotivoCom").Value = lnIdMotivoCom
			EndWith
		EndIf

		Return .T.		
	EndFunc
	
EndDefine

**************************************************************************************
define class FACAjuste As cWrapper OlePublic
**************************************************************************************
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovAj)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb,lnIdMovAj);
			))
	EndFunc
	*===================================================================	
	*===================================================================
	Function LeerxFac(lcXmlErr,lcTerminal,lcReqFormats,lnIdbFactProv,lnIdMovFactProv)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerxFac(lnIdbFactProv,lnIdMovFactProv);
			))
	EndFunc
	*===================================================================	

	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto();
			))
	EndFunc
	*===================================================================

	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lcTipoAjuste, lcEstadoBP, lcPais, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml, lcTipoAjuste, lcEstadoBP, lcPais, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp);
			))
	EndFunc
	*===================================================================
		

ENDDEFINE


