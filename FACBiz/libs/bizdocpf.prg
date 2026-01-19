* BizDocPF.Prg
* Clases para manejo de una entidad:
* Consulta Factura Pro-Forma / Liquidación en Consignación
* Creado por Damián Palumbo 1/3/2002

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizDocPF as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "FACDocPF"
	DataServer = "FAC"
	PrefijoSp  = "FACDocPF_"

	*===================================================================	
	Function i_ListarXCod(lnSecuencia1, lnSecuencia2)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXCod",lnSecuencia1, lnSecuencia2)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXFechaGen(lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXFechaGen",lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXOC(lnTipoOC,lnOrden, lnEmpresa, lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarXOC",lnTipoOC,lnOrden, lnEmpresa, lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXCCFechaGen(lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXCCFechaGen",lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXProvDivFhGen(lnProveedor,lnDivision,lfDesdeProv,lfHastaProv, lnEmpresa, lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXProvDivFhGen",lnProveedor,lnDivision,lfDesdeProv,lfHastaProv, lnEmpresa, lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc

EndDefine

**************************************************************************************
define class DocPF as CWrapper olepublic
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
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovFP)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnIdb,lnIdMovFP);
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
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
	*===================================================================
	Function ListarXCod(lcXmlErr,lcTerminal,lcReqFormats,lnSecuencia1,lnSecuencia2,lnEmpresa,lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXCod(lnSecuencia1, lnSecuencia2);
			))
	EndFunc
	*===================================================================
	Function ListarXFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXFechaGen(lfDesdeGen,lfHastaGen, lnEmpresa, lnRegion);
			))
	EndFunc
	*===================================================================
	Function ListarXOC(lcXmlErr,lcTerminal,lcReqFormats,lnTipoOC,lnOrden, lnEmpresa, lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXOC(lnTipoOC,lnOrden, lnEmpresa, lnRegion);
			))
	EndFunc
	*===================================================================
	Function ListarXCCFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXCCFechaGen(lnCC,lfDesdeCC,lfHastaCC, lnEmpresa, lnRegion);
			))
	EndFunc
	*===================================================================
	Function ListarXProvDivFhGen(lcXmlErr,lcTerminal,lcReqFormats,lnProveedor,lnDivision,lfDesdeProv,lfHastaProv, lnEmpresa, lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXProvDivFhGen(lnProveedor,lnDivision,lfDesdeProv,lfHastaProv, lnEmpresa, lnRegion);
			))
	EndFunc
	*===================================================================
ENDDEFINE
