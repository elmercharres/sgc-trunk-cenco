* Biztipomovimiento.Prg
* Clases para manejo de una entidad:
* tipomovimiento - Tipo de Documento

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizMotivosCom as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "MotivosCom"
	DataServer = "FAC" 
	PrefijoSp  = "FACMotivosCom_"
	
	*===================================================================
	Function TraerxTipo(lcTipo)
	*===================================================================
		Local lcIdMotivo
		
		lcIdMotivo = This.ProcEjecutarRet( "TraerxTipo", lcTipo)
		Return Iif(This.IsOk,lcIdMotivo,Null)
	EndFunc
	*===================================================================
	Function i_ListarTodos()
		*-- Lista todos los motivos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("ListarTodos")
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	
	* Agregado por Daniel Lacunza el 16/05/2006
	* *******************************************
	*===================================================================
	Function i_LeerxIdMotivoCom(lnIdMotivoCom)
	*===================================================================
		Local lcValor 	
		lcValor = This.ProcEjecutarRet("LeerxIdMotivoCom", lnIdMotivoCom)		
	
		Return Iif(This.IsOk,lcValor,Null)
	EndFunc
	*===================================================================
	* *******************************************
	
EndDefine

**************************************************************************************
define class MotivosCom as CWrapper olepublic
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
	Function ListarTodos(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarTodos();
			))
	EndFunc
	*===================================================================

	* Agregado por Daniel Lacunza el 16/05/2006
	* *******************************************
	*===================================================================
	Function LeerxIdMotivoCom(lcxmlerr,lcterminal,lcreqformats,lnIdMotivoCom)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.BizEnt.i_LeerxIdMotivoCom(lnIdMotivoCom);
			))
	Endfunc
	*===================================================================	
	* *******************************************
		
EndDefine 

