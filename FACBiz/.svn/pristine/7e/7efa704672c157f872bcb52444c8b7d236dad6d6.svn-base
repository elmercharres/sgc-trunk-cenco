***********************************************************************************
* bizRanking.Prg
* Ranking de Empresas para InterCompany
***********************************************************************************

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define class bizRanking as CBizEntSimple
**************************************************************************************

	NomEntidad = "Ranking"			
	DataServer = "FAC"			
	PrefijoSp = "FACRanking_"	

	*===================================================================
	Function i_LeerPos(lnIdEmpresa)
	*===================================================================
		Local loRs, lnPos
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .GetRsAdo("Leer",lnIdEmpresa)
			If This.IsOk
				If VarType(loRs) = 'O' and loRs.RecordCount = 1
					lnPos = loRs.Fields("Posicion").Value
				Else
					* This.Err.SetFrom(.Err, .Err.Value)
					This.Err.SetNew( 250, "No se pudo obtener la posición del ranking" ) 
				EndIf			
			EndIf
		EndWith

		Return Iif(This.IsOk, lnPos, Null)
	EndFunc
	*===================================================================

	*===================================================================
	Function i_LeerRegionFact(lnIdEmpresa)
	*===================================================================
		Local loRs, lnIdRegion 
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .GetRsAdo("Leer",lnIdEmpresa)
			If This.IsOk
				If VarType(loRs) = 'O' and loRs.RecordCount = 1
					lnIdRegion = loRs.Fields("IdRegionFact").Value
				Else
					* This.Err.SetFrom(.Err, .Err.Value)
					This.Err.SetNew( 251, "No se pudo obtener la posición del ranking" ) 
				EndIf			
			EndIf
		EndWith

		Return Iif(This.IsOk, lnIdRegion, Null)
	EndFunc
	*===================================================================

EndDefine

**************************************************************************************
define class Ranking as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function LeerPos(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_LeerPos(lnIdEmpresa);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function LeerRegionFact(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_LeerRegionFact(lnIdEmpresa);
			))
	Endfunc
	*===================================================================

EndDefine

