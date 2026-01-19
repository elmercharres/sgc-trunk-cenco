#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizFacProvC as BizFacProv
**************************************************************************************

	NomEntidad  = "FacProvC"
	Estado		= ESTADO_BP_CORRECTO

	*===================================================================
	Function i_Insertar_Old(lcXml, lcPais) 
	*===================================================================	
	*override
* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND 
		Local lcXmlCtaCte, lcXmlAsiento 
		Local lcResult, lcXmlRet 
		
		* Local lnIdTempDescOc, lnIdTempDtoCaja, lnIdTempDescarga
		* Local lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga 

*		Local lcNDXml 
*		lcNDXml = ""
* Fin Agregado			

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar(beTipoValInse)
		EndIf 

		*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		EndIf

		If This.IsOk 
* Removido 31-10-2002 
*!*				This.CrearCursorNotasDebitoXML()
*!*				This.InsertarEnNotasDebitoXML( TIPOCOMP_BOLETOPAGO, This.Idb, This.IdInterno, This.Estado )
* Fin Removido 31-10-2002 
* 18-11-2002 
*!*				This.BPCorrectoPreparar( This.Idb, This.IdInterno,;
*!*									@lnIdTempDescOc, @lnidTempDtoCaja, @lnIdTempDescarga,;
*!*									@lcXmlDescOc, @lcXmlDtoCaja, @lcXmlDescarga,;
*!*									@lcXmlCtaCte, @lcXmlAsiento, .F.)
			This.BPCorrectoPreparar(This.Idb, This.IdInterno, ; 
								@lnIdTempND, @lcXmlND, @lcXmlCtaCteND, @lcXmlAsientoND, ; 
								@lcXmlCtaCte, @lcXmlAsiento, .F.) 
* Fin 18-11-2002 
* Removido 31-10-2002 
*!*				lcNDXml = This.GenerarXMLNotasDebito()
* Fin Removido 31-10-2002 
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
		*-- se hace depues de la insercion en manliba para poder utilizar 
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
* 18-11-2002 
*!*				lcResult = This.InvocarT("t_Insertar", lcXml, ;
*!*							lnIdTempDescOc, lnIdTempDtoCaja, lnIdTempDescarga, ;
*!*							lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga, ;
*!*							lcXmlCtaCte, lcXmlAsiento)
			lcResult = This.InvocarT("t_Insertar", lcXml, ; 
							lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
							lcXmlCtaCte, lcXmlAsiento) 
* Fin 18-11-2002 
* Fin Modificado						
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

* Agregado al Estandar Por Juan Pablo Rodriguez
* ??? * 
*!*			If This.UsaManliba 
*!*				This.BPCorrectoEliminarTMP(lnIdTempDescOc, lnidTempDtoCaja, lnIdTempDescarga) 
*!*			EndIf 
* ??? * 
* Fin Agregado

* Agregado al Estandar Por Juan Pablo Rodriguez
* Fin Agregado

		If This.IsOk
			lcXmlRet = This.InsertarEnNotas(lcResult, TIPOCOMP_BOLETOPAGO, This.IdB, This.IdInterno, '') 
		EndIf

		If Used("Impuestos")
			USE IN Impuestos
		Endif

		lcXml 			= Null 
		lcXmlND 		= Null 
		lcXmlCtaCteND 	= Null 
		lcXmlAsientoND 	= Null 
		lcXmlCtaCte 	= Null 
		lcXmlAsiento 	= Null 

		* lcXmlDescOc 	= Null
		* lcXmlDtoCaja	= Null
		* lcXmlDescarga	= Null

* 		lcNDXml 		= Null

* Modificado al Estandar Por Juan Pablo Rodriguez
*		Return Iif(This.IsOk, lcResult, Null)
* 		Return Iif(This.IsOk, lcNDXml, Null) 
		Return Iif(This.IsOk, lcXmlRet, Null) 		
* Fin Modificado		
	EndFunc
	
	*===================================================================
*!*		Function t_Insertar(lcXml, ;
*!*							lnIdTempDescOc, lnIdTempDtoCaja, lnIdTempDescarga, ;
*!*							lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga, ;
*!*							lcXmlCtaCte, lcXmlAsiento)
	Function t_Insertar_Old(lcXml, ; 
						lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
						lcXmlCtaCte, lcXmlAsiento) 
	*===================================================================
		Local lcXmlRet 
		Local lcRet 
			
* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lnIdbFP, lnIdMovFP, lcTS
* Fin Agregado
		lcXmlRet 	= '' 
		lcRet 		= Null 
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 
		
* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			* Cambiar Estado Proforma		
			With This.Res.GetRs(This.NomTabla)
				lnIdbFP		= .Fields("IdbFP").Value 
				lnIdMovFP	= .Fields("IdMovFP").Value 
				lcTS		= .Fields("TS").Value 
			EndWith
			
			With This.CrearNuevaEnt("FACPF")
				If Not .MarcarAsociada(lnIdbFP, lnIdMovFP, lcTS)
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
			* Fin Cambiar Estado Proforma
		Endif
* Fin Agregado

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk 
* 18-11-2002 
*!*				lcXmlRet = This.BPCorrectoActualizar(lnIdTempDescOc, lnidTempDtoCaja, lnIdTempDescarga,;
*!*										lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga,;
*!*										lcXmlCtaCte, lcXmlAsiento)
			lcXmlRet = This.BPCorrectoActualizar(lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
									lcXmlCtaCte, lcXmlAsiento) 
* Fin 18-11-2002 
		Endif
* Fin Agregado		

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

* 		Return lcRet
		Return Iif(This.IsOk, lcXmlRet, Null) 
	EndFunc
	*===================================================================

	*===================================================================
	Function i_Insertar(lcXml, lcPais) 
	*===================================================================	
	*override
* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND 
		Local lcXmlCtaCte, lcXmlAsiento 
		Local lcResult, lcXmlRet 
* Fin Agregado			

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar(beTipoValInse)
		EndIf 

		*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		EndIf

		If This.IsOk 
			This.BPCorrectoPreparar(This.Idb, This.IdInterno, ; 
								@lnIdTempND, @lcXmlND, @lcXmlCtaCteND, @lcXmlAsientoND, ; 
								@lcXmlCtaCte, @lcXmlAsiento, .F.) 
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
		*-- se hace depues de la insercion en manliba para poder utilizar 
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
			lcResult = This.InvocarT("t_Insertar", lcXml, ; 
							lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
							lcXmlCtaCte, lcXmlAsiento) 
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		If This.IsOk
			lcXmlRet = This.InsertarEnNotas(lcResult, TIPOCOMP_BOLETOPAGO, This.IdB, This.IdInterno, '') 
		EndIf

		If Used("Impuestos")
			USE IN Impuestos
		Endif

		lcXml 			= Null 
		lcXmlND 		= Null 
		lcXmlCtaCteND 	= Null 
		lcXmlAsientoND 	= Null 
		lcXmlCtaCte 	= Null 
		lcXmlAsiento 	= Null 

		Return Iif(This.IsOk, lcXmlRet, Null) 		
	EndFunc
	
	*===================================================================
	Function t_Insertar(lcXml, ; 
						lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
						lcXmlCtaCte, lcXmlAsiento) 
	*===================================================================
		Local lcXmlRet 
		Local lcRet 
			
* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lnIdbFP, lnIdMovFP, lcTS
* Fin Agregado

		lcXmlRet 	= '' 
		lcRet 		= Null 
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 
		
* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk
			* Cambiar Estado Proforma		
			With This.Res.GetRs(This.NomTabla)
				lnIdbFP		= .Fields("IdbFP").Value 
				lnIdMovFP	= .Fields("IdMovFP").Value 
				lcTS		= .Fields("TS").Value 
			EndWith
			
			With This.CrearNuevaEnt("FACPF")
				If Not .MarcarAsociada(lnIdbFP, lnIdMovFP, lcTS)
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
			* Fin Cambiar Estado Proforma
		Endif
* Fin Agregado

* Agregado al Estandar Por Juan Pablo Rodriguez
		If This.IsOk 
			lcXmlRet = This.BPCorrectoActualizar(lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ; 
									lcXmlCtaCte, lcXmlAsiento) 
		Endif
* Fin Agregado		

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

		Return Iif(This.IsOk, lcXmlRet, Null) 
	EndFunc
	*===================================================================

	*===================================================================
	Function PrepGuardar( lnTipoVal)
	*===================================================================
		Local lnIdbFP, lnIdMovFP
		Local lcFijo, lcVar, lcFijoArt, lcVarArt

		With This.Res.GetRs(This.NomTabla)
			If .RecordCount > 0
				lnIdbFP		= .Fields("IdbFP").Value 
				lnIdMovFP	= .Fields("IdMovFP").Value 
			Endif
		EndWith

		With This.CrearNuevaEnt("FACPF", This.Res)
			If Not .TraerValorizacionTotal(lnIdbFP, lnIdMovFP, @lcFijo, @lcVar, @lcFijoArt, @lcVarArt)
				This.Err.SetFrom( .Err, .err.value )
			EndIf
		EndWith
		
		With This.SubEnt[3]  && Totales del Proveedor
			If Not .NuevoV()
				This.Err.SetFrom( .Err, .err.value )
			Endif
			
			If Not .CopiarDatos(This.Res, lcFijo, lcVar, 1, .F.)
				This.Err.SetFrom( .Err, .err.value )
			Endif
		EndWith

		Return This.IsOk

	EndFunc
	*===================================================================

	*===================================================================
	Function i_LeerFacturaAsoc(tnIdbFP, tnIdMovFP)
	*===================================================================
	* Devuelve un XML con las Facturas asociadas a la Pro-Forma
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcLeer( "LeerFacturaAsoc", tnIdbFP, tnIdMovFP )
		Return Iif( This.IsOk, This.Res.Save(), Null )
	EndFunc

EndDefine

**************************************************************************************
define class FacProvC as CWrapper olePublic
**************************************************************************************
	*===================================================================
	Function LeerCompletoPartes(lcXmlErr,lcTerminal,lcReqFormats, lnIdb, lnIdMovP)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompletoPartes(lnIdb,lnIdMovP);
			))
	EndFunc

	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto();
			))
	EndFunc
	*===================================================================

	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lcPais)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml, lcPais);
			))
	EndFunc

	*===================================================================
	Function TraerValorizacionTotal(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovP)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_TraerValorizacionTotal(lnIdb, lnIdMovP);
			))
	EndFunc
	
	*===================================================================
	Function LeerFacturaAsoc(lcXmlErr,lcTerminal,lcReqFormats, tnIdbFP, tnIdMovFP )
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerFacturaAsoc(tnIdbFP, tnIdMovFP);
			))
	EndFunc


EndDefine


