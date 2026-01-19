***********************************************************************************
* bizASCCuentaJDE.Prg
* Plan de cuentas de JDE
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


**************************************************************************************
Define class bizTipoArtiPrueba as CBizEntSimple
**************************************************************************************
	NomEntidad = "TipoArtiPrueba"			
	DataServer = "FAC"			
	PrefijoSp  = "FACTipoArtiPrueba_"	

Enddefine

**************************************************************************************
Define class TipoArtiPrueba as CWrapper olepublic
**************************************************************************************
	*===================================================================
	* Listar
	* - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE
	*
	* Output (XML):
	* Cuenta objeto
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================
Enddefine
