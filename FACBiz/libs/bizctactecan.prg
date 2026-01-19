* BizFACCtaCteCan.Prg
* Clases para manejo de una entidad:
* TipoArtiPrueba: entidad tipos de articulo

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


**************************************************************************************
define class bizCtaCteCan as CBizDetalleEntConId
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "CtaCteCan"		
	DataServer = "FAC"			&& apunta a PAG
	PrefijoSp  = "FACCtaCteCan_"	
	
enddefine
