#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizParametrosImp as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'ParametrosImp'
	DataServer = 'FAC'
	PrefijoSp  = 'FACParametrosImp_'
         
	*===================================================================	
	Function I_ObtenerIva()
	*===================================================================
		Return This.ObtenerIva()
	EndFunc

	*===================================================================	
	Function ObtenerIva()
	*===================================================================
		Local lcValor
		This.Leer(3)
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
	Function ObtenerIvaCompras()
	*===================================================================
		Local lcValor
		This.Leer(4)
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
	Function ObtenerParam(lnParam)
	*===================================================================
		Local lcValor
		This.Leer(lnParam)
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
	Function I_ObtenerMargen()
	*===================================================================
		Return This.ObtenerMargen()
	EndFunc

	*===================================================================	
	Function ObtenerMargen()
	*===================================================================
		Local lcValor
		This.Leer(7)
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
	Function I_ObtenerCantidadMaxima()
	*===================================================================
		Return This.ObtenerCantidadMaxima()
	EndFunc

	*===================================================================	
	Function ObtenerCantidadMaxima()
	*===================================================================
		Local lcValor
		This.Leer(10)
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

EndDefine
             
**************************************************************************************
define class ParametrosImp as CWrapper olepublic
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
	Function ObtenerIVA(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ObtenerIva();
			))
	EndFunc
	*===================================================================
	Function ObtenerMargen(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ObtenerMargen();
			))
	EndFunc
	*===================================================================
	Function ObtenerCantidadMaxima(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ObtenerCantidadMaxima();
			))
	EndFunc

	*===================================================================
	Function ObtenerParam(lcXmlErr,lcTerminal,lcReqFormats,lnParam)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.ObtenerParam(lnParam);
			))
	EndFunc

EndDefine

