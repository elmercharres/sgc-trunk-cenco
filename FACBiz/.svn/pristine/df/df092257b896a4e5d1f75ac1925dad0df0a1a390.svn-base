#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizGfgMensual as CBizEntPpalConId
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'GfgMensual'
	DataServer = 'FAC'
	PrefijoSp  = 'FACGfgMensual_'
	CampoIdInterno = 'IdMov'
	ClaseDsc = "DscEntMult"

	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
*	NomSubEnt[1] = 'GfgMensualDet'
             

	*===================================================================
	Function PrepGuardar( lnTipoVal)
	*===================================================================
		Local loRs as adodb.recordset, loEnt, lnIdMov
		loEnt = This.CrearNuevaEnt("Contador")
		If Not loEnt.IsOk
			This.Err.SetFrom( loEnt.Err )
		EndIf
		If This.IsOk
			loRs = This.RES.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.MoveFirst
				*!*	El primer registro ya viene con el IdMov obtenido con ObtenerIdInterno()
				loRs.MoveNext
				DO While This.IsOk And Not loRs.Eof
					lnIdMov = loEnt.ObtenerIdMovGfgMensual(loRs.Fields("Idb").Value)
					If Not loEnt.IsOk
						This.Err.SetFrom( loEnt.Err, loEnt.Err.Value)
					EndIf
					loRs.Fields("IdMov").Value  	= lnIdMov
					loRs.MoveNext
				Enddo
			EndIf
		EndIf
		loRs	= null
		loEnt	= null

		Return This.IsOK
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
				This.IdInterno = .ObtenerIdMovGFGMensual(lors.Fields("Idb").Value)
				*!*	Modifica el campo Scanning agregándole el IdMov obtenido
				lnScanning = Alltrim(loRs.Fields("Scanning").Value) + Alltrim(Str(This.IdInterno))
				loRs.Fields("Scanning").Value = Alltrim(lnScanning)
			Endif
		EndWith
		
		loRs	= null
		Return This.isOk
	EndFunc

	*===================================================================
	Function i_ListarxTipoFecha(lcTipoPresent, lnMes, lnIdEmpresa, lnIdregion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxTipoFecha", lcTipoPresent, lnMes, lnIdEmpresa, lnIdregion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_LeerCompleto( lnId)
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		*		This.Leer(lnIdCtaCte)
		*-- Lee Detalle
             
		If This.IsOk
*!*				With This.CrearSubEnt( 'GfgMensualDet')
*!*					If not .LeerN( lnId)
*!*						This.Err.SetFrom( .Err)
*!*					EndIf 
*!*				EndWith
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
*!*				With This.CrearSubEnt('GfgMensualDet')
*!*					If not .NuevoV()
*!*						This.Err.SetFrom( .Err)
*!*					EndIf 
*!*				EndWith
		EndIf
             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc
EndDefine
             
             
             
**************************************************************************************
define class GfgMensual as CWrapper olepublic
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
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnId);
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
	Function ListarxTipoFecha(lcxmlerr,lcterminal,lcreqformats, lcTipoPresent, lnMes, lnIdEmpresa, lnIdregion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxTipoFecha(lcTipoPresent, lnMes, lnIdEmpresa, lnIdregion);
			))
	Endfunc
	*===================================================================
ENDDEFINE


