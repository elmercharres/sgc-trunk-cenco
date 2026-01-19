* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizFACPFPR as BizFACParte
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "FACPFPR"
	DataServer = "FAC"
	PrefijoSp  = "FACPFPR_"
	
	*===================================================================		
	Function EliminarReal(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		Return This.ProcEjecutar("EliminarReal", lnIdTipoComp, lnIdb, lnIdMov)
	EndFunc

**************************************************************************************
EndDefine
**************************************************************************************
