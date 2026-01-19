#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizAjusteArti as BizFacArtValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "AjusteArti"
	DataServer = "FAC"
	PrefijoSp  = "FACAjusteArti_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValArti_"
	MANModificado = "E"
	
	NomTablaFijo = "AjusteArtiFijo"
	NomTablaVariable = "AjusteArtiVar"

EndDefine

