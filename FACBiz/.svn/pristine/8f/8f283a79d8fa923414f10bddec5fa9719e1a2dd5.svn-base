***********************************************************************************
* BizFacTercSapProvDet.prg
* Estructura de Interface con SAP de Proveedores - Detalle
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCompEnvioProvDET as CBizDetalleEnt
**************************************************************************************

	NomEntidad = "SAPCompEnvioProvDET"
	DataServer = "FAC"
	PrefijoSp  = "SAPCompEnvioProvDET_"

	*===================================================================
	Function LeerxXML(lcXML, lcTagXML)
	*===================================================================
		RETURN This.i_LeerxXML(lcXML, lcTagXML)
	ENDFUNC

	*===================================================================
	Function i_LeerxXML(lcXML, lcTagXML)
	*===================================================================
		LOCAL lcRetXML
	
		This.ProcLeer("LeerxXML", lcXML, lcTagXML)
		IF This.Isok
			RETURN .T.
		ENDIF
		
		Return .Null.

	ENDFUNC
ENDDEFINE