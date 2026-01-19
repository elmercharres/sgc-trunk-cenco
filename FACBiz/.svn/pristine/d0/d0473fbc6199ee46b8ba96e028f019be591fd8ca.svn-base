* BizDocAPagar.Prg
* Clases para manejo de una entidad:
* Contiene servicios utilizados desde pagos que afectan a los documentos a pagar,
* (facturas del proveedor, NDD, NDP, NCD y NCP)

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class BizDocAPagar as CBizEntSimple
**************************************************************************************
	NomEntidad = "FACDocAPagar"
	DataServer = "FAC"
	PrefijoSp  = "FACDocAPag_"

	*===================================================================	
	Function i_ListarConceptosFijosxXML(lcXMLDoc, lcTag)
		If This.ProcListar("ListarConcFijosxXML", lcXMLDoc, lcTag)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarConceptoVariablexXML(lnIdConcepto, lcXMLDoc, lcTag)
		If This.ProcListar("ListarConcVarxXML", lnIdConcepto, lcXMLDoc, lcTag)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
EndDefine

**************************************************************************************
Define class DocAPagar as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function ListarConceptosFijosxXML(lcXmlErr,lcTerminal,lcReqFormats,lcXMLDoc, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarConceptosFijosxXML(lcXMLDoc, lcTag);
			))
	EndFunc
	*===================================================================
	Function ListarConceptoVariablexXML(lcXmlErr,lcTerminal,lcReqFormats,lnIdConcepto, lcXMLDoc, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarConceptoVariablexXML(lnIdConcepto, lcXMLDoc, lcTag);
			))
	EndFunc
	*===================================================================
EndDefine
