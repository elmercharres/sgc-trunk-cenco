#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACprovTotProv as BizFACTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "FACProvTotProv"
	DataServer = "FAC"
	PrefijoSp = "FACProvTotProv_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACVaToProv_"	

	NomTablaFijo = "FACProvTotalProvFijo"
	NomTablaVariable = "FACProvTotalProvVar"
	MANModificado = "P"

	ForzarSubEnt = "FACProvTotProvIVA,FACProvTotProvReten"
	
* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "FACProvTotProvIVA"
	NomSubEnt[2] = "FACProvTotProvReten"

	*================================
	Function CargarRetencionesFAC ()
	*================================
	With This.SubEnt[2]
		If Not .CargarRetencionesFAC()
			this.err.setfrom( .err, .err.value )	
		EndIf
	EndWith
	
	Return This.IsOk
	*================================
	EndFunc
	*================================

EndDefine