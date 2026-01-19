* BizLiqConsig.Prg
* Clases para manejo de una entidad:
* Consulta Factura Pro-Forma / Liquidación en Consignación

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizLiqConsig as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "LiqConsig"
	DataServer = "FAC"
	PrefijoSp = "FACLiqConsig_"

*===================================================================	
	Function i_ListarXNro(lnSecuencia1, lnSecuencia2)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXNro",lnSecuencia1, lnSecuencia2)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
*===================================================================
	Function i_ListarXFecGen(lfDesdeGen,lfHastaGen)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXFecGen",lfDesdeGen,lfHastaGen)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
*===================================================================
	
EndDefine

**************************************************************************************
define class LiqConsig as CWrapper olepublic
**************************************************************************************

	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
			))
	EndFunc
	*===================================================================
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml);
			))
	EndFunc
	*===================================================================
	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Eliminar(lnId);
			))
	EndFunc
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
	*===================================================================
	Function ListarXNro(lcXmlErr,lcTerminal,lcReqFormats,lnSecuencia1,lnSecuencia2)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXNro(lnSecuencia1, lnSecuencia2);
			))
	EndFunc
	*===================================================================
	Function ListarXFecGen(lcXmlErr,lcTerminal,lcReqFormats,lfDesdeGen,lfHastaGen)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXFecGen(lfDesdeGen,lfHastaGen);
			))
	EndFunc
ENDDEFINE
