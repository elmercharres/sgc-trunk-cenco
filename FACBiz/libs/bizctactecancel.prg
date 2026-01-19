* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizCtaCteCancel as CBizDetalleEntConId
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "CtaCteCancel"
	DataServer = "FAC"
	PrefijoSp  = "FACCtaCteCancel_"
EndDefine

