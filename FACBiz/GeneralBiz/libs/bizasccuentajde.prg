***********************************************************************************
* bizASCCuentaJDE.Prg
* Plan de cuentas de JDE
***********************************************************************************

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCCuentaJDE as CBizEntSimple
**************************************************************************************
	NomEntidad = "ASCCuentaJDE"			
	DataServer = "ASC"			
	PrefijoSp = "ASCCuentaJDE_"	
	
	*===================================================================
	* ExistexCuentaObj
	* - - - - - - - - -
	* Se fija si existe una cuenta objeto en el plan de cuentas de JDE
	*
	* Input:
	* Cuenta objeto a verificar si existe
	*
	* Output:
	* S/N
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ExistexCuentaObj(lcCuentaObj)

		Local lcExiste
			
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			.Execute("ExistexCuentaObj", lcCuentaObj)
			If not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
				lcExiste = .Null.
			Else
				lcExiste = .AdoCmd.Parameters("@cValorRetorno").Value
			EndIf
		EndWith
		Return lcExiste

	EndFunc
 	*===================================================================

	*===================================================================
	* ListarxRango
	* - - - - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE, para un
	* rango de cuentas objeto
	*
	* Input:
	* Cuenta objeto desde
	* Cuenta objeto hasta
	*
	* Output (XML):
	* Cuenta objeto
	* Descripción
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function i_ListarxRango(CuentaObjDesde, CuentaObjHasta, TipoCuentaContable)
		If Vartype(TipoCuentaContable) = 'L'
			TipoCuentaContable = ""
		Endif
		If This.ProcListar("ListarxRango", CuentaObjDesde, CuentaObjHasta, TipoCuentaContable)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	*===================================================================

	*===================================================================
	* ListarxDesc
	* - - - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE, que
	* empiecen con cierta Desc
	*
	* Input:
	* Comienzo de la Desc
	*
	* Output (XML):
	* Cuenta objeto
	* Descripción
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function i_ListarxDesc(Descrip, TipoCuentaContable)
		If Vartype(TipoCuentaContable) = 'L'
			TipoCuentaContable = ""
		Endif
		If This.ProcListar("ListarxDesc", Descrip, TipoCuentaContable)
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	*===================================================================

*!*		*===================================================================
*!*		* ValidarDatosAInsertar
*!*		* - - - - - - - - - - -
*!*		*
*!*		* Input
*!*		* -----
*!*		* Descripcion:	ej. "Cuenta Ventas SM 1", "Compras", etc.
*!*		* NroCuenta:	12 dígitos de unidad de negocios + 4 de Cta obj + subcuenta (4 dígitos max)
*!*		*				Si es cuenta modelo, unidad de negocios = 2 espacios + 10 ceros
*!*		* Estado:		A = Activo
*!*		*				I = Inactivo
*!*		*				X = Dada de baja
*!*		* Imputable:	S = Cuenta Imputable
*!*		*				N = Cuenta Modelo
*!*		* Subcuenta:	S = La cuenta tiene subcuenta (es de nivel 8 en JDE)
*!*		* 				N = La cuenta no tiene subcuenta, es una cuenta objeto (es de nivel 7 en JDE)
*!*		* Rubro:		A = Cuenta de Activo
*!*		*				P = Cuenta de Pasivo
*!*		*				N = Cuenta de Patrimonio Neto
*!*		*				R = Cuenta de Resultado
*!*		*===================================================================
*!*		Protected Proc ValidarDatosAInsertar(tcDescripcion, tcNroCuenta, tcEstado, tcImputable, tcSubcuenta, tcRubro)
*!*			
*!*			If Empty(tcDescripcion)
*!*				This.Err.SetNew(1, "Descripción vacía")
*!*				Return .F.
*!*			Endif
*!*			
*!*			If Not Between(Len(tcNroCuenta),16,20)
*!*				This.Err.SetNew(2, "La longitud de la cuenta contable es incorrecta")
*!*				Return .F.
*!*			Endif

*!*			If Not InList(tcEstado, "A", "I", "X")
*!*				This.Err.SetNew(3, "Estado de la cuenta inválido")
*!*				Return .F.
*!*			Endif
*!*			
*!*			If Not InList(tcSubcuenta, "S", "N")
*!*				This.Err.SetNew(4, "Campo Subcuenta inválido")
*!*				Return .F.
*!*			Endif

*!*			If Not InList(tcImputable, "S", "N")
*!*				This.Err.SetNew(5, "Campo Imputable inválido")
*!*				Return .F.
*!*			Endif

*!*			If Not InList(tcRubro, "A", "P", "N", "R")
*!*				This.Err.SetNew(6, "Campo Rubro inválido")
*!*				Return .F.
*!*			Endif

*!*			Return .T.
*!*		EndProc
*!*		*===================================================================

*!*		*===================================================================
*!*		* Insertar
*!*		* - - - - -
*!*		* Inserta una cuenta contable en el plan de cuentas de JDE.
*!*		* Vienen cuantas imputables, modelos con y sin subcuentas
*!*		*
*!*		* Input
*!*		* -----
*!*		* Descripcion:	ej. "Cuenta Ventas SM 1", "Compras", etc.
*!*		* NroCuenta:	12 dígitos de unidad de negocios + 4 de Cta obj + subcuenta (4 dígitos max)
*!*		*				Si es cuenta modelo, unidad de negocios = 10 ceros
*!*		* Estado:		A = Activo
*!*		*				I = Inactivo
*!*		*				X = Dada de baja
*!*		* Imputable:	S = Cuenta Imputable
*!*		*				N = Cuenta Modelo
*!*		* Subcuenta:	S = La cuenta tiene subcuenta (es de nivel 8 en JDE)
*!*		* 				N = La cuenta no tiene subcuenta, es una cuenta objeto (es de nivel 7 en JDE)
*!*		* Rubro:		A = Cuenta de Activo
*!*		*				P = Cuenta de Pasivo
*!*		*				N = Cuenta de Patrimonio Neto
*!*		*				R = Cuenta de Resultado
*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		Function i_Insertar(tcDescripcion, tcNroCuenta, tcEstado, tcImputable, tcSubcuenta, tcRubro)
*!*			
*!*			If This.ValidarDatosAInsertar(tcDescripcion, tcNroCuenta, tcEstado, tcImputable, tcSubcuenta, tcRubro)
*!*				*-- Si la cuenta es Imputable, a la tabla de Imputables
*!*				If tcImputable = "S"		
*!*					This.PrefijoSp = "ASCCuentaImputableJDE_"	
*!*					This.ProcEjecutar("Insertar", tcNroCuenta, tcDescripcion, tcEstado)
*!*				Else
*!*					*-- Si la cuenta es Modelo y vienen con subcuenta, a la tabla de Subcuentas
*!*					*-- La cuenta objeto puede llegar antes o después, pero se supone que llega 
*!*					*-- y se inserta cuando llegue
*!*					If tcSubcuenta = "S"
*!*						This.PrefijoSp = "ASCSubcuentaJDE_"	
*!*						This.ProcEjecutar("Insertar", Substr(tcNroCuenta,13,4), Substr(tcNroCuenta,17,4), tcDescripcion, tcEstado)
*!*					*-- Si la cuenta es Modelo y no tiene subcuenta, es una cuenta objeto
*!*					Else
*!*						This.PrefijoSp = "ASCCuentaObjetoJDE_"	
*!*						This.ProcEjecutar("Insertar", Substr(tcNroCuenta,13,4), tcDescripcion, tcRubro, tcEstado)
*!*					Endif
*!*				Endif
*!*				
*!*				This.PrefijoSp = "ASCCuentaJDE_"	
*!*			EndIf
*!*			
*!*			Return Iif(This.IsOk, Space(0), Null)
*!*		EndFunc
*!*		*===================================================================

*!*		*===================================================================
*!*		Function i_RecibirInsertar( lcData, lcInterfaz, lcTrkId)
*!*			* Convierte XML a cursores
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcRet
*!*			Local lcDescripcion, lcNroCuenta, lcEstado, lcImputable, lcSubcuenta, lcRubro
*!*			
*!*			*-- parsea el XML a un DOM (no genera tablas ni RS)
*!*			If not This.Res.LoadAny( lcData)
*!*				This.Err.SetFrom( This.Res.Err)
*!*			EndIf 

*!*			*-- genera cursor/es por cada tabla contenida en el XML
*!*			If This.IsOk and not This.Res.NodeToCursor("Data/*/CuentaJDE", "WkCab", ;
*!*							"Schemas\asccuentajde_recibirinsertar_cab.xsd")
*!*				This.Err.SetFrom( This.Res.Err)
*!*			EndIf 

*!*			Select WkCab
*!*			Scan
*!*				If This.IsOk
*!*					lcDescripcion	= Alltrim(WkCab.Descripcion)
*!*					lcNroCuenta		= Space(2) + Alltrim(WkCab.NroCuenta)
*!*					lcEstado		= WkCab.Estado
*!*					lcImputable		= WkCab.Imputable
*!*					lcSubcuenta		= WkCab.SubCuentasn
*!*					lcRubro			= WkCab.Rubro
*!*					This.Insertar1(lcDescripcion, lcNroCuenta, lcEstado, lcImputable, lcSubcuenta, lcRubro)
*!*				EndIf
*!*			EndScan
*!*			
*!*			If Used("WkCab")
*!*				USE In WkCab
*!*			EndIf

*!*			Return Iif(This.IsOk, Space(0), Null)

*!*		EndFunc

*!*		*===================================================================
*!*		Function Insertar1(tcDescripcion, tcNroCuenta, tcEstado, tcImputable, tcSubcuenta, tcRubro)
*!*		*===================================================================
*!*			
*!*			If This.ValidarDatosAInsertar(tcDescripcion, tcNroCuenta, tcEstado, tcImputable, tcSubcuenta, tcRubro)
*!*				*-- Si la cuenta es Imputable, a la tabla de Imputables
*!*				If tcImputable = "S"		
*!*					This.PrefijoSp = "ASCCuentaImputableJDE_"	
*!*					This.ProcEjecutar("Insertar", tcNroCuenta, tcDescripcion, tcEstado)
*!*				Else
*!*					*-- Si la cuenta es Modelo y vienen con subcuenta, a la tabla de Subcuentas
*!*					*-- La cuenta objeto puede llegar antes o después, pero se supone que llega 
*!*					*-- y se inserta cuando llegue
*!*					If tcSubcuenta = "S"
*!*						This.PrefijoSp = "ASCSubcuentaJDE_"	
*!*						This.ProcEjecutar("Insertar", Substr(tcNroCuenta,13,4), Substr(tcNroCuenta,17,4), tcDescripcion, tcEstado)
*!*					*-- Si la cuenta es Modelo y no tiene subcuenta, es una cuenta objeto
*!*					Else
*!*						This.PrefijoSp = "ASCCuentaObjetoJDE_"	
*!*						This.ProcEjecutar("Insertar", Substr(tcNroCuenta,13,4), tcDescripcion, tcRubro, tcEstado)
*!*					Endif
*!*				Endif
*!*				
*!*				This.PrefijoSp = "ASCCuentaJDE_"	
*!*			EndIf
*!*			Return Iif(This.IsOk, Space(0), Null)
*!*		EndFunc
*!*		*===================================================================

Enddefine

**************************************************************************************
Define class ASCCuentaJDE as CWrapper olepublic
**************************************************************************************
	*===================================================================
	* Listar
	* - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE
	*
	* Output (XML):
	* Cuenta objeto
	* Descripción
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================

	*===================================================================
	* ListarxRango
	* - - - - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE, para un
	* rango de cuentas objeto
	*
	* Input:
	* Cuenta objeto desde
	* Cuenta objeto hasta
	*
	* Output (XML):
	* Cuenta objeto
	* Descripción
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ListarxRango(lcXmlErr,lcTerminal,lcReqFormats, CuentaObjDesde, CuentaObjHasta, TipoCuentaContable)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxRango(CuentaObjDesde, CuentaObjHasta, TipoCuentaContable);
			))
	EndFunc
	*===================================================================

	*===================================================================
	* ListarxDesc
	* - - - - - -
	* Obtiene las cuentas objeto del plan de cuentas de JDE, que
	* empiecen con cierta Desc
	*
	* Input:
	* Comienzo de la Desc
	*
	* Output (XML):
	* Cuenta objeto
	* Descripción
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ListarxDesc(lcXmlErr,lcTerminal,lcReqFormats, Descrip, TipoCuentaContable)

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxDesc(Descrip, TipoCuentaContable);
			))
	EndFunc
	*===================================================================

*!*		*===================================================================
*!*		* Insertar
*!*		* - - - - -
*!*		* Inserta una cuenta contable en el plan de cuentas de JDE.
*!*		* Vienen cuantas imputables, modelos con y sin subcuentas
*!*		*
*!*		* Input
*!*		* -----
*!*		* Descripcion
*!*		* NroCuenta
*!*		* Estado
*!*		* Imputable
*!*		* Subcuenta
*!*		* Rubro
*!*		*
*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		Function Insertar(lcXmlErr,lcTerminal,lcReqFormats, ;
*!*					Descripcion, NroCuenta, Estado, Imputable, Subcuenta, Rubro)
*!*			Return This.RetornarResultado( @lcXmlErr, ;
*!*				Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
*!*					This.BizEnt.i_Insertar(Descripcion, NroCuenta, Estado, ;
*!*											Imputable, Subcuenta, Rubro);
*!*				))
*!*		EndFunc
*!*		*===================================================================
*!*		Function RecibirInsertar(lcXmlErr,lcTerminal,lcReqFormats,Data,Interfaz,Tracking_ID)
*!*			Return This.RetornarResultado( @lcXmlErr, ;
*!*				Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
*!*					This.BizEnt.i_RecibirInsertar(Data,Interfaz,Tracking_ID);
*!*				))
*!*		EndFunc
Enddefine
