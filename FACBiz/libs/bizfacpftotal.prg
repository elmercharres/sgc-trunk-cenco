#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACPFTotal as BizFacTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "FACPFTotal"
	DataServer = "FAC"
	PrefijoSp  = "FACPFTotal_"

	NomTablaFijo = "TraerTotalVal"
	NomTablaVariable = "TraerTotalValVar"	

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotal_"
	MANModificado = "E"

	ForzarSubEnt = "FACPFArti"

	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
	NomSubEnt[1] = "FACPFArti"
		
EndDefine
