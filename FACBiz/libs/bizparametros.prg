#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizParametros as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'Parametros'
	DataServer = 'FAC'
	PrefijoSp  = 'FACParametros_'

	*===================================================================	
	Function ObtenerParam(lcIdParam,lnIdEmpresa,lnIdRegion)
	*===================================================================
		Local lcValor
		This.Leer(lcIdParam,lnIdEmpresa,lnIdRegion)
		If This.IsOk
			With This.Res.GetRs(This.NomTabla)
				If .Recordcount > 0
					lcValor = .Fields("Valor").value
				Else
					lcValor = ''
				EndIf
			EndWith			
		EndIf
		Return Iif(This.IsOk, lcValor, Null)
	EndFunc
	*===================================================================
	Function Actualizar(lnIdEmpresa,lnIdRegion,lcIdParam,lcEstado)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar( "Actualizar",lnIdEmpresa,lnIdRegion,lcIdParam,lcEstado)
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ObtenerParam2(lnIdParametro)
	*===================================================================
	Local lcRetorno

	lcRetorno = This.ProcEjecutarRet('ObtenerParametro',lnIdparametro)
	
	Return Iif(This.IsOk, lcRetorno, Null)
	
	EndFunc
	*===================================================================
EndDefine
             
             
             
**************************************************************************************
define class Parametros as CWrapper olepublic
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
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId,lnIdEmpresa,lnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId,lnIdEmpresa,lnIdRegion);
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
	Function ObtenerParam(lcXmlErr,lcTerminal,lcReqFormats,lnParam)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.ObtenerParam(lnParam);
			))
	ENDFUNC
	*===================================================================
	Function ObtenerParam2(lcXmlErr,lcTerminal,lcReqFormats,lnParam)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ObtenerParam2(lnParam);
			))
	EndFunc
EndDefine
