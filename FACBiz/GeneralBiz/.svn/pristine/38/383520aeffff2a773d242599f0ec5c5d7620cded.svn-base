***********************************************************************************
* bizASCSubcuentaJDE.Prg
* Plan de cuentas de JDE - subcuentas
***********************************************************************************

#include "GeneralSha\Libs\ADO.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCSubcuentaJDE as CBizEntSimple
**************************************************************************************
	NomEntidad = "ASCSubcuentaJDE"			
	DataServer = "ASC"			
	PrefijoSp = "ASCSubcuentaJDE_"	
	

	*===================================================================
	* Listar
	* - - - -
	* Obtiene las subcuentas de una cuenta objeto del plan de cuentas de JDE
	*
	* Input:
	* Cuenta objeto 
	*
	* Output (XML):
	* Id Subcuenta
	* Nº Subcuenta
	* Descripción Subcuenta
	* Estado de la subcuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function i_Listar(CuentaObj)
		If This.ProcListar("Listar", CuentaObj)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	*===================================================================

	*===================================================================
	* TraerSubcuentas
	* - - - - - - - -
	* Obtiene las subcuentas del plan de cuentas de JDE
	*
	* Input:
	* XML con <IdSubcuenta>
	*
	* Output (XML):
	* Id Subcuenta
	* Nº Subcuenta
	* Descripción Subcuenta
	*===================================================================
	Function TraerSubcuentas(lcXMLSubcuentas, lcNombreCursor)
		If Not This.TraerDatos( lcNombreCursor, "TraerxId", lcXMLSubcuentas, "Subcuentas")
			If This.IsOk
				This.Err.SetNew(, "No se encuentra la información de las subcuentas")
			Endif
		Endif
	EndFunc
	*===================================================================

 	*===================================================================
	Protected Function TraerDatos( lcNombreTabla, lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
	* Ejecuta un SP y devuelve el cursor con los datos
	* 
	* Input:
	* lcNombreTabla: nombre de la tabla de datos obtenida
	* lcSp: nombre del SP a ejecutar
	* lvClaveXX: parámetros enviados al SP
	* 
	* Output:
	* Cursor con los datos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes
		Local loRs As ADODB.Recordset
		Local loRsEarly As ADODB.Recordset	&& GL - Memory Leak
		
		* Ejecuto el SP, cargando los datos en el Resource
		loRes = This.Global.GetResource()
		loRes.SetReqFormats('DS.ADO')
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .GetRsAdo(lcSp,lvClave1,lvClave2,lvClave3,lvClave4)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				* Obtiene un cursor con los resultados
				If loRs.State = adStateOpen
					If Not loRs.Eof()
						*GL* Modificado por Gabriel Lavini
						*GL* Memory Leak
						*GL* loRs.ActiveConnection = Null
						loRsEarly = GetInterface(loRs,"{00000556-0000-0010-8000-00AA006D2EA4}")
						loRsEarly.ActiveConnection = Null
						loRsEarly = Null
						*GL* Hasta aca
						loRes.AddRs(loRs, lcNombreTabla)
						This.ResourceToCursor(loRes)
						loRs.Close()
						loRs = Null
						Return .T.
					EndIf
				EndIf
			EndIf
		EndWith
		
		Return .F.
	EndFunc 
 	*===================================================================

	***********************************************************************************
	* Funciones útiles para el manejo del objeto Resource
	***********************************************************************************

 	*===================================================================
	Protected Proc ResourceToCursor(loSourceRes)
	* Crea un cursor a partir de los datos contenidos en un Resource
	* 
	* Input:
	* loSourceRes: Resource con los datos para el cursor
	* 
	* Output:
	* Cursor con los datos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loAuxRes
		
		loAuxRes= This.Global.GetResource()
		loAuxRes.DefaultTableType = 'C'
		loAuxRes.SetReqFormats('DS.ADO')
		loAuxRes.Load(loSourceRes.Save())

		If loAuxRes.Err.Value <> 0
			This.Err.SetFrom(loAuxRes.Err,loAuxRes.Err.Value)
		Endif

	EndProc 
 	*===================================================================


Enddefine

**************************************************************************************
Define class ASCSubcuentaJDE as CWrapper olepublic
**************************************************************************************
	*===================================================================
	* Listar
	* - - - -
	* Obtiene las subcuentas de una cuenta objeto del plan de cuentas de JDE
	*
	* Input:
	* Cuenta objeto 
	*
	* Output (XML):
	* Id Subcuenta
	* Nº Subcuenta
	* Descripción Subcuenta
	* Estado de la subcuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats, CuentaObjeto)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar(CuentaObjeto);
			))
	EndFunc
	*===================================================================

Enddefine
