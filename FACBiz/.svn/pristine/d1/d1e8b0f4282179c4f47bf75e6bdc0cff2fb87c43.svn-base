#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizGFG as CBizEntPpal
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'GFG'
	DataServer = 'FAC'
	PrefijoSp  = 'FACGFG_'
	CampoIdInterno = 'IdMov'
	Protected Idb
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
	NomSubEnt[1] = 'GFGPr'
             
	*===================================================================
	Function i_ListarxCod(lnIdb, lnIdMov)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxCod", lnIdb, lnIdMov)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxFechaGen(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxFechaGen", lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxFechaDecla(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxFechaDecla", lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxCCDeclarar(lnnroCC, ldfechadesde, ldfechahasta)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxCCDeclarar", lnnroCC, ldfechadesde, ldfechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxCCFecha(lnnroCC, ldfechadesde, ldfechahasta)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxCCFecha", lnnroCC, ldfechadesde, ldfechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxEmpRegFh(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxEmpRegFh", lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lnScanning
		Local lors As adodb.recordset		
		lors = This.res.getrs(This.nomentidad)

		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de FACdContPF
				This.Idb		= lors.Fields("Idb").Value
				This.IdInterno 	= .ObtenerIdMovGFG(This.Idb)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
				*!*	Modifica el campo Scanning agregándole el IdMov obtenido
				lnScanning = Alltrim(loRs.Fields("Scanning").Value) + Alltrim(Str(This.IdInterno))
				loRs.Fields("Scanning").Value = Alltrim(lnScanning)
			Endif
		EndWith

		lors = null

		Return This.isOk
	EndFunc


	*===================================================================
	Function i_AsociarNroBanco(lnIdb, lnIdMov, lnNroGuiaBanco, lcTS)
	*===================================================================
	*!*	Modifica el nro. de GFG
		* Invoca al SP AsociarNroBanco
		*
		With This.Global.getcmd( This.dataserver, This.prefijosp)
			If Not .execute('AsociarNroBanco',lnIdb, lnIdMov, lnNroGuiaBanco, lcTS)
				This.err.setfrom(.err)
			Endif
		Endwith
		Return ''
	Endfunc

	*===================================================================
	Function i_LeerCompleto(lnIdb,lnIdMov)
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
				This.Leer(lnIdb,lnIdMov)
		*-- Lee Detalle

		If This.IsOk
			With This.CrearSubEnt( 'GFGPr')
				If not .LeerN(lnIdb,lnIdMov)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()
             
		If This.IsOk
			With This.CrearSubEnt('GFGPr')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc
	
	*===================================================================
	Function i_Insertar(lcXml)
	*===================================================================	
*override
		Local lcNumero, lcXmlPartes, lcResult 
		

		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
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
		With This.SubEnt[1] 
			lcXmlPartes = .GenerarXMLPartes("Partes")
			If Not .IsOk
				This.Err.SetFrom(.err)
			EndIf
		EndWith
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
			lcXml = This.Res.Save(This.NomEntidad,"*")			
		EndIf
		*-- invoca al componente transaccional y retorna
		If This.IsOk
* Modificado al Estandar Por Juan Pablo Rodriguez
*			lcResult = This.InvocarT("t_Insertar", lcXml)
			lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlPartes)
* Fin Modificacion
		EndIf
		*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		* Ini Juan Pablo Rodriguez
		If This.IsOK
			lcNumero = Padl(This.Idb,4,"0") + "-" + Padl(This.IdINTERNO,8,"0")
		EndIf
		* Fin Juan Pablo Rodriguez
		
		Return Iif(This.IsOk, lcNumero, Null)
	EndFunc

	
	*===================================================================
	Function t_Insertar(lcXml, lcXmlPartes)
	*===================================================================
		Local lcRet, lcTagPartes 

		If This.IsOk
			** Cambiar el Estado en SGL
			lcTagPartes = "Partes"		
			This.InvocarOtraApp( , "SGL", "RecepFaena", "AsignarEstGuia", lcXmlPartes, lcTagPartes)
		EndIf

		If This.IsOK
			lcRet = DoDefault(lcXml)
		EndIf
		
		Return Iif(This.IsOK, lcRet, Null)
	EndFunc
	*===================================================================

EndDefine
             
             
             
**************************************************************************************
define class GFG as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================

	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
			))
	EndFunc
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb,lnIdMov);
			))
	EndFunc
	*===================================================================	
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto();
			))
	EndFunc
	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml);
			))
	EndFunc
	*===================================================================
	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Eliminar(lnId);
			))
	EndFunc
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
	*===================================================================
	Function ListarxCod(lcxmlerr,lcterminal,lcreqformats,lnIdb,lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxCod(lnIdb, lnIdMov);
			))
	Endfunc
	*===================================================================
	Function ListarxFechaGen(lcxmlerr,lcterminal,lcreqformats, lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxFechaGen(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta);
			))
	Endfunc
	*===================================================================
	Function ListarxFechaDecla(lcxmlerr,lcterminal,lcreqformats, lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxFechaDecla(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta);
			))
	Endfunc
	*===================================================================
	Function ListarxCCDeclarar(lcxmlerr,lcterminal,lcreqformats, lnnroCC, ldfechadesde, ldfechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxCCDeclarar(lnnroCC, ldfechadesde, ldfechahasta);
			))
	Endfunc
	*===================================================================
	Function AsociarNroBanco(lcxmlerr,lcterminal,lcreqformats, lnIdb, lnIdMov, lnNroGuiaBanco, lcTS)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_AsociarNroBanco(lnIdb, lnIdMov, lnNroGuiaBanco, lcTS);
			))
	Endfunc
	*===================================================================
	Function ListarxCCFecha(lcxmlerr,lcterminal,lcreqformats, lnnroCC, ldfechadesde, ldfechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxCCFecha(lnnroCC, ldfechadesde, ldfechahasta);
			))
	Endfunc
	*===================================================================
	Function ListarxEmpRegFh(lcxmlerr,lcterminal,lcreqformats, lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxEmpRegFh(lnIdEmpresa, lnIdRegion, ldfechadesde, ldfechahasta);
			))
	Endfunc
	*===================================================================

ENDDEFINE
