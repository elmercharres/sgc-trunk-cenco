* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizFACPFArti as BizFacArtValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "FacPFArti"
	DataServer = "FAC"
	PrefijoSp  = "FACPFArti_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValArti_"
	MANModificado = "E"
	
	NomTablaFijo = "TraerxArtVal"
	NomTablaVariable = "TraerxArtValVar"

EndDefine

