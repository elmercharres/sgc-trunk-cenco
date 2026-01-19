* bizimpuestoprov.Prg
* Clases para manejo de una entidad:

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizImpuestoProv as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "ImpuestoProv"
	DataServer = "FAC" 
	PrefijoSp  = "FACImpuestoProv_"
	
EndDefine

**************************************************************************************
Define Class ImpuestoProv As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
			))
	EndFunc
EndDefine

