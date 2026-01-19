#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizAjusteTotProv as  BizFACTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AjusteTotal'
	DataServer = 'FAC'
	PrefijoSp  = 'FACAjusteTotProv_'

	NomTablaFijo = "AjusteTotProvVal"
	NomTablaVariable = "AjusteTotProvValVar"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotal_"
	MANModificado = "P"

	ForzarSubEnt = "AjusteTotProvIVA"
	
* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
	NomSubEnt[1] = "AjusteTotProvIVA"
	
EndDefine
             