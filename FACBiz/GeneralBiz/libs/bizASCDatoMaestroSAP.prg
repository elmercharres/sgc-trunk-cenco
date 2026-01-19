***********************************************************************************
* bizASCCuentaSAP.Prg
* Plan de cuentas de SAP
**********************************************************************************
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCDatoMaestroSAP as CBizEntSimple
**************************************************************************************
	NomEntidad = "ASCDatoMaestroSAP"			
	DataServer = "ASC"			
	PrefijoSp = "ASCDatoMaestroSAP_"	
	
	********************************************************************************
	Function i_ListarxRango(CuentaDesde, CuentaHasta)
		If This.ProcListar("ListarxRango", CuentaDesde, CuentaHasta)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	********************************************************************************
	Function i_ListarxDesc(Descrip)
		If This.ProcListar("ListarxDesc", Descrip)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	********************************************************************************
	Function i_ListarxId(lnid)
		If This.ProcListar("Listarxid", lnid)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	***********************************************************************************

	
Enddefine

**************************************************************************************
Define class ASCDatoMaestroSAP as CWrapper olepublic
**************************************************************************************
	***********************************************************************************
	Function ListarxRango(lcXmlErr,lcTerminal,lcReqFormats, CuentaDesde, CuentaHasta)
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxRango(CuentaDesde, CuentaHasta);
			))
	EndFunc
	***********************************************************************************
	Function ListarxDesc(lcXmlErr,lcTerminal,lcReqFormats, Descrip)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxDesc(Descrip);
			))
	EndFunc
	***********************************************************************************
	Function ListarxId(lcXmlErr,lcTerminal,lcReqFormats, lnid)
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxId(lnid);
			))
	EndFunc
	***********************************************************************************
Enddefine
