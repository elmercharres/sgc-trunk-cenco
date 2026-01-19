 ***********************************************************************************
* SAPRepositorioPROV.prg
* Estructura de Interface con SAP de Proveedores - cabecera
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPRepositorioPROV as CBizEntSimple
**************************************************************************************
	NomEntidad = "SAPRepositorioPROV"
	DataServer = "FAC"
	PrefijoSp  = "SAPRepositorioPROV_"	
	UsarBts2004 = .T.   		
	CorteControl = 3000	
	*===================================================================
	Function i_Listar()
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "Listar")
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc		
ENDDEFINE

************************************************************************************
DEFINE CLASS SAPRepositorioPROV As cwrapper OlePublic
************************************************************************************
	*===================================================================
	Function Listar(lcxmlerr,lcterminal,lcreqformats)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_Listar();
			))
	Endfunc
	*===================================================================
ENDDEFINE