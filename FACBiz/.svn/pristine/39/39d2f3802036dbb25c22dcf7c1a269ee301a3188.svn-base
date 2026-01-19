* bizconceptprov.Prg
* Clases para manejo de una entidad:
* tipomovimiento - Tipo de Documento

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizConcepProv as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "ConcepProv"
	DataServer = "FAC" 
	PrefijoSp  = "FACConcepProv_"
	
	*===================================================================
	Function ListarxIdOrden(lnIdOrden)
	*===================================================================

		This.res.ReqFormats = "TS.ATT"
		If This.ProcListar( "ListarxIdOrden", lnIdOrden)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc
	*===================================================================
	Function i_ListarxXmlIdOrden(lcXml, lcTag)
	*===================================================================
		This.res.ReqFormats = "TS.ATT"
		If This.ProcListar( "ListarxXmlIdOrden", lcXml, lcTag)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc

EndDefine

**************************************************************************************
Define Class ConcepProv As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function ListarxXmlIdOrden(lcXmlErr,lcTerminal,lcReqFormats, lcXml, lcTag)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ListarxXmlIdOrden(lcXml, lcTag);
			))
	EndFunc
EndDefine

