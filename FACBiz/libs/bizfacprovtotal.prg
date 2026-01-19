#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACProvTotal as BizFACTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "FACProvTotal"
	DataServer = "FAC"
	PrefijoSp = "FACProvTotal_"

	NomTablaFijo = "TraerTotalVal"
	NomTablaVariable = "TraerTotalValVar"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotal_"
	MANModificado = "E"

	ForzarSubEnt = "FACProvArti,FACProvTotalIVA"
	
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "FACProvArti"
	NomSubEnt[2] = "FACProvTotalIVA"

EndDefine