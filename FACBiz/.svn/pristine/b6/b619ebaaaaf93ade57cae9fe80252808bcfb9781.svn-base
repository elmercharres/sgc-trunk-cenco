#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNdNcProv as BizNota
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad 		= "FACNdNcProv"
	GeneraAsiento 	= .T.
	GeneraCtaCte  	= .T.
	NumeracionLegal = .F.

	*===================================================================
	Function i_ListarxPendientes(lnidTipocomp,lncc,lnempresa,lnregion,lnProveedor,lnDivision)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxPendientes",lnidTipocomp,lncc,lnempresa,lnregion,lnProveedor,lnDivision)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarxPendientesAsoc(lnidTipocomp,lnNroAsoc)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxPendientesAsoc",lnidTipocomp,lnNroAsoc)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc

	*===================================================================

	*===================================================================
	FUNCTION i_ExisteComp ( lnIdTipoCompDet, lnPrefijo, lnNroNota, lnIdp)
		* Valida si existe el comprobante por prefijo y nro. nota
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcExiste
		
		*-- comprueba se existe el comprobante
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
				.Execute("ExisteComp", lnIdTipoCompDet, lnPrefijo, lnNroNota, lnIdp)
					If not .IsOk
						This.Err.SetFrom( .Err, .Err.Value)
						lcExiste = .Null.
					Else
						lcExiste = .AdoCmd.Parameters("@cValorRetorno").Value
					EndIf
		EndWith
		
		Return lcExiste
	Endfunc
	*===================================================================

EndDefine

**************************************************************************************
define class NdNcProv as CWrapper olepublic
**************************************************************************************

	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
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
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml,lcPais);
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
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto();
			))
	EndFunc
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb, lnIdMov, lnIdTipoComp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb, lnIdMov, lnIdTipoComp);
			))
	EndFunc
	*===================================================================
	Function ListarxPendientes(lcXmlErr,lcTerminal,lcReqFormats,lnidTipocomp,lncc,lnempresa,lnregion,lnProveedor,lnDivision)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxPendientes(lnidTipocomp,lncc,lnempresa,lnregion,lnProveedor,lnDivision);
			))
	EndFunc
	*===================================================================
	Function ListarxPendientesAsoc(lcXmlErr,lcTerminal,lcReqFormats,lnidTipocomp,lnNroAsoc)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxPendientesAsoc(lnidTipocomp,lnNroAsoc);
			))
	EndFunc
	*===================================================================    
	Function ExisteComp(lcXmlErr,lcTerminal,lcReqFormats, lnIdTipoCompDet, lnPrefijo, lnNroNota, lnIdp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ExisteComp( lnIdTipoCompDet, lnPrefijo, lnNroNota, lnIdp);
			))
	EndFunc
	*===================================================================    
EndDefine
