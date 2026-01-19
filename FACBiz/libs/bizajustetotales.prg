#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizAjusteTotales as  CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AjusteTotales'
	DataServer = 'FAC'
	PrefijoSp  = 'FACAjusteTotales_'
             
EndDefine
             