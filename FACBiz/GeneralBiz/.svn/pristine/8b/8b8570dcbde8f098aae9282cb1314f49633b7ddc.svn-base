***********************************************************************************
* bizASCCuentaSAP.Prg
* Plan de cuentas de SAP
***********************************************************************************

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCCuentaSAP as CBizEntSimple
**************************************************************************************
	NomEntidad = "ASCCuentaSAP"			
	DataServer = "ASC"			
	PrefijoSp = "ASCCuentaSAP_"	
	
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
	Function i_ListarxIdCuentaSAP(tnIdCuentaSAP)
		If This.ProcListar("ListarxIdCuentaSAP", tnIdCuentaSAP)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	********************************************************************************
	Function i_ListarCuentasxRango(lcCuentaSAPDesde,lcCuentaSAPHasta)
		If This.ProcListar("ListarCuentasxRango", lcCuentaSAPDesde,lcCuentaSAPHasta)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	********************************************************************************
	Function i_ListarxCuenta(lcXMlCuenta, lxTagCuenta)
		If This.ProcListar("ListarxCuenta", lcXMlCuenta, lxTagCuenta)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	********************************************************************************
	Function i_LeerCuentaJDEConRelacionSAP(lnIdCuentaSAP)
		If This.ProcLeer( "LeerCuentaJDEConRelacionSAP",lnIdCuentaSAP)
			Return This.Res.Save()
		EndIf
		Return NULL
	EndFunc
	********************************************************************************

	********************************************************************************
	Function i_Leer(lnIdCuenta)
		 
		If This.ProcLeer( "Leer",lnIdCuenta)
			Return This.Res.Save()
		EndIf
		Return NULL
	EndFunc
	********************************************************************************

Enddefine

**************************************************************************************
Define class ASCCuentaSAP as CWrapper olepublic
**************************************************************************************

	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnIdCuenta)
		 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
				Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnIdCuenta);
			))
	Endfunc

	
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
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
	Function ListarxIdCuentaSAP(lcXmlErr,lcTerminal,lcReqFormats, tnIdCuentaSAP)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxIdCuentaSAP(tnIdCuentaSAP);
			))
	EndFunc
	***********************************************************************************
	Function ListarCuentasxRango(lcXmlErr,lcTerminal,lcReqFormats, lcCuentaSAPDesde,lcCuentaSAPHasta)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarCuentasxRango(lcCuentaSAPDesde,lcCuentaSAPHasta);
			))
	EndFunc
	***********************************************************************************
	Function ListarxCuenta(lcXmlErr,lcTerminal,lcReqFormats, lcXMlCuenta, lxTagCuenta)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxCuenta(lcXMlCuenta, lxTagCuenta);
			))
	EndFunc
	***********************************************************************************
	Function LeerCuentaJDEConRelacionSAP(lcXmlErr,lcTerminal,lcReqFormats,lnIdCuentaSAP)
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCuentaJDEConRelacionSAP(lnIdCuentaSAP);
			))
	EndFunc	
	
	***********************************************************************************
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)   
	Return This.RetornarResultado( @lcXmlErr, ;
		Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Nuevo();
		))
	EndFunc
	***********************************************************************************
		
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml);
			))
	Endfunc
	
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	ENDFUNC
	
Enddefine
