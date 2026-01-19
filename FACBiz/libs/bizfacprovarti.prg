#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizFACProvArti as BizFacArtValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "FACProvArti"
	DataServer = "FAC"
	PrefijoSp = "FACProvArti_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValArti_"
	MANModificado = "E"
	
	NomTablaFijo = "TraerxArtVal"
	NomTablaVariable = "TraerxArtValVar"

EndDefine
