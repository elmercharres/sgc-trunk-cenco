* CBizEnt.Prg
* Clases genéricas para manejo de Entidades (Business Objects)
* =============================================================================
* Historia de modificaciones
* - - - {JMM-2005.07.14} José M. Marcenaro - - - - - - - - - - - - - - - - - -
* El método ProcLeerEx se modifica para invocar a DscEnt.CargarRsAdo
* Ver historia de modificaciones en DscEnt.prg
* - - - {GL-2006.07.20} Gabriel Lavini - - - - - - - - - - - - - - - - - - - -
* El método InvocarT se modifica para invocar al componente ContextManager 
* que se encarga de iniciar el Contexto Transaccional.
* =============================================================================

#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"


**************************************************************************************
Define class CBizEnt as CBiz
	* CBizEnt: Clase base común.
	**********************************************************************************

	* Propiedades de cada entidad
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE Biz.... concreta
	Protected DataServer  && servidor y database (p/buscar en Ini)
	DataServer = ""  && se asigna en cada entidad concreta. Ejemplo: "MNL"
	Protected PrefijoSp  && prefijo de los SP
	PrefijoSp = ""  && se asigna en cada entidad concreta. Ejemplo: "MNLLocal_"
	NomEntidad = ""  && se asigna en cada entidad concreta (ProperCase)
	NomEntidadBts = ""  && (par publicación BizTalk) 
	                    && opcionalmente puede asignarse en cada entidad concreta (ProperCase)
	                    && si está en blanco toma lo definido en NomEntidad
	Protected NomTabla
	NomTabla = ""  && se asigna en cada entidad concreta (default nombre entidad)
	* Otras, opcionales (BizTalk Server, etc)

	* AutoGenerarMsgBts - generación automática de mensajes BizTalk en los eventos del SGC
	* 	(Insertar, Modificar).
	* 	ATENCION! Si el método i_Insertar / i_Modificar estan reemplazados, asegurarse de 
	* 	que tambien contengan las invocaciones correspondientes a GenerarMsgBtsFromTables.
	*   Para los métodos Eliminar siempre debe invocarse expresamente a GenerarMsgBtsFromXml
	Protected AutoGenerarMsgBts  
	AutoGenerarMsgBts = .F. && se asigna en cada entidad concreta

	Protected ComprimirMsgBts
	ComprimirMsgBts = .F.	&& indica si se comprime el mensaje que va por MSMQ

	* UsarBts2004 - enviar el mensaje a la cola MSMQ definida en el bloque [BIZTALK2004] del INI
	Protected UsarBts2004
	UsarBts2004 = .F. && se asigna en cada entidad concreta
	
	* UsarBtsFile - enviar el mensaje a un File en el Path definido en la entrada FPathName del INI
	Protected UsarBtsFile
	UsarBtsFile = .F. && se asigna en cada entidad concreta
	
	* Propiedades auxiliares de uso interno
	Protected ClaseDsc
	ClaseDsc = "DscEnt"  && se puede reasignar subclases (o entidades concretas)
	Protected ResPropio
	ResPropio = Null	&& esta ref. se asigna en el obj. para el cual se crea el Res
	Protected Res
	Res = Null			&& esta ref. (Res propio o ajeno) es la que usa siempre
	Protected MsgBts   && mensaje generado (en i_..) para enviar a BTS (en TDispatcher)
	MsgBts = ""
	Protected ReplaceFieldsBtsCount
	ReplaceFieldsBtsCount = 0
	Protected ReplaceFieldsBts[10,3]

	* Propiedades auxiliares para el manejo de transacción con el ContextManager
	Protected TransactionConfig, TransactionIsolationLevel, TransactionTimeout
	TransactionConfig = CSC_CreateTransactionIfNecessary
	TransactionIsolationLevel = COMAdminTxIsolationLevelReadCommitted
	TransactionTimeout = 180	&& en segundos
	
    * Identificador de sesion para tablas temporarias (Solo para Entidades Complejas...)
	IdTemp = Null   && ver método ObtenerIdTemp()

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	Function Listar(lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcListar( , lvClave1, lvClave2, lvClave3, lvClave4)
	Endfunc

	*===================================================================
	Function Leer( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una entidad existente (UN registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If IsNull( lvClave1)  && es un error tratar de leer sin clave. Usar Nuevo()
			This.Err.SetNew( , "Clave inválida para leer los datos", This.Class)
			Return .F.
		Endif
		Return This.ProcLeer( , lvClave1, lvClave2, lvClave3, lvClave4)
	Endfunc

	*===================================================================
	Function Nuevo()
		* Devuelve una entidad nueva (campos en blanco o con valores default)
		* IMPORTANTE: si se invoca a este método base y luego se modifican
		* datos del recordset, DEBE invocarse nuevamente a .UpdateBatch
		* para que "consolide" las modif. antes de que se realize el Res.Save
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcLeer( , Null) Then
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		Return This.IsOk
	Endfunc

	*===================================================================
	Function Eliminar( lvClave1, lvClave2, lvClave3, lvClave4)
		* Elimina una entidad (y sus subentidades) por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcEjecutar( "Eliminar" , lvClave1, lvClave2, lvClave3, lvClave4)
	EndFunc
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos generales de uso interno
	*
	*===================================================================
	Protected Function ProcListar( lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
		* Carga en el Res una (o más) lista/s XML de registros de la entidad
		* con los nombres definidos dentro del stored procedure
		* - lcSp [opc] es el SUFIJO (sin guion) del stored p. a invocar
		* - si se omite lcSp asume "Listar"
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarStrXml(This.Res, lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc 

	*===================================================================
	Function ProcListarExArray( lcSp, laClaves as Variant@)
		* - si se omite lcSp asume "Listar"
		* Hay que llamarlo de la siguiente manera
		*	Dimension laNomArray[2]
		*	laNomArray[1] = lcXml
		*	laNomArray[2] = lcTag
		*	Return This.ProcListarExArray( "ListarXempreg", @laNomArray)
		*------------------------------------------------------
		Local ln
		Local lcStrFormat, lcXml
		Local loSB
		Local loErr

		*--Si lcSp viene vacio toma que es un listar
		lcSp = Iif(Empty(lcSp),"Listar",lcSp)
		lcStrFormat = 'TS.ATT'
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSP)
			.Prepare(lcSp)

			&& Testea error despues de intentar preparar el SP 
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				loErr = CreateObject("Err")
				&& Da valor a los parámetros del SP
				ln = 2
				For each lcParam in laClaves
					loErr.Do("lvP1.Value = lvP2", .AdoCmd.Parameters.Item(beCantParSpUniv + ln), lcParam)				
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
						Exit
					EndIf
					*.AdoCmd.Parameters.Item(beCantParSpUniv + ln).Value = lcParam
					ln = ln + 1
				Next
				loErr = Null
				
				If This.IsOk
					lcXml = .GetStrXml(@lcStrFormat)

					If Not .IsOk
						This.Err.SetFrom( .Err, .Err.Value)
					Else
						*-- agrega wrapper <Tables>
						If Left(This.Res.ReqFormats,2) # "XX" Then
							loSB = CreateObject("cStringBuilder")
							loSB.Append("<Tables Format='")
							loSB.Append(lcStrFormat)
							loSB.Append("'>")
							loSB.Append(lcXml)
							loSB.Append("</Tables>")
							loSB.Append(Chr(13))

							lcXml = loSB.GetString()
							loSB = Null
						Else
							If lcStrFormat = "DS.ADO" Then
								lcStrFormat = "XX.ADO"
							EndIf 
						EndIf 
						*-- carga en el Res, verifica que formato sea adecuado
						If Not This.Res.AddStr(lcXml, lcStrFormat)
							This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
						EndIf 
					EndIf
				EndIf
			Endif
		EndWith

		Return This.IsOk
	EndFunc
	*===================================================================
	Function ProcListarEx( lcSp, lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8,lvClave9,lvClave10, ;
			lvClave11,lvClave12,lvClave13,lvClave14,lvClave15,lvClave16,lvClave17,lvClave18,lvClave19,lvClave20)
		* Se lo  puede llamar de esta manera
		*	If This.ProcListarEx( "ListarXxml", lcXml, lcTag)
		*		This.Res.Save
		*	EndIf
		*	Return null
		*------------------------------------------------------
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarStrXml(This.Res, lcSp, lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8,lvClave9,lvClave10, ;
					lvClave11,lvClave12,lvClave13,lvClave14,lvClave15,lvClave16,lvClave17,lvClave18,lvClave19,lvClave20)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc
	*===================================================================
	Protected Function ProcLeer( lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
		* Carga en el Res el Rs ADO correspondiente a una entidad (uno o mas regs)
		* con el nombre especificado por .NomTabla
		* - lcSp [opc] es el SUFIJO (sin guion) del stored p. a invocar
		* - si se omite lcSp asume "Leer"
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarRsAdo(This.Res, This.NomTabla, lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc

	*===================================================================
	Protected Function ProcLeerEx( lcSp, lvClave1, lvClave2, lvClave3, lvClave4, lvClave5, lvClave6, lvClave7, lvClave8)
		*--Se subclasa para que reciba mas de 4 parametros
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		* --- nuevo desde acá {JMM-2005.07.14}
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarRsAdo(This.Res, This.NomTabla, lcSp, lvClave1, lvClave2, lvClave3, lvClave4, lvClave5, lvClave6, lvClave7, lvClave8)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
		* --- nuevo hasta acá {JMM-2005.07.14}

*!*	 --- ANULADO desde acá {JMM-2005.07.14}
*!*			Local loRs, loRs2
*!*		
*!*			*-- crea objeto Cmd y lo invoca
*!*			With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
*!*				loRs = .GetRsAdo( Iif(Empty(lcSp),"Leer",lcSp),;
*!*						lvClave1,lvClave2,lvClave3,lvClave4, lvClave5, lvClave6, lvClave7, lvClave8)
*!*				If Not .IsOk
*!*					This.Err.SetFrom( .Err, .Err.Value)
*!*				Else
*!*					*-- agrega Rs al Resource
*!*					loRs2 = loRs.Clone
*!*					loRs2.ActiveConnection = Null
*!*					This.Res.AddRs( loRs2, This.NomTabla)
*!*				EndIf 
*!*			If Not .IsOk
*!*				This.Err.SetFrom( .Err, .Err.Value)
*!*			EndIf
*!*			EndWith
*!*			Return This.IsOk
*!*	 --- ANULADO hasta acá {JMM-2005.07.14}
	EndFunc 

	*===================================================================
	Protected Function ProcInsertar( lcSp)
		* Inserta en la base de datos el/los registros del Rs ADO correspondiente 
		* del Res (segun .NomTabla) independientemente de su EditMode
		* - lcSp [opc] es el SUFIJO (sin guion) del stored p. a invocar
		* - si se omite lcSp asume "Insertar"
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp, This.idTemp)
			lcRet = .Insertar(This.Res, This.NomTabla, lcSp)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc 

	*===================================================================
	Protected Function ProcModificar( lcSp)
		* Modifica en la base de datos el registro del Rs ADO correspondiente 
		* del Res (segun .NomTabla) independientemente de su EditMode
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza ProcActualizar
		* - lcSp [opc] es el SUFIJO (sin guion) del stored p. a invocar
		* - si se omite lcSp asume "Modificar"
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp, This.idTemp)
			lcRet = .Modificar(This.Res, This.NomTabla, lcSp)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc 

	*===================================================================
	Protected Function ProcActualizar( lcSpI, lcSpE, lcSpM, lcCodAcc)
		* INSERTA y/o MODIFICA en la base de datos el/los registros 
		* del Rs Ado CON CAMBIOS PENDIENTES (segun su EditMode)
		* y ELIMINA todos los regs. del Rs correspondiente a eliminados.
		* Este procedimiento se usa para ACTUALIZAR (A,B,M) UNO O MUCHOS regs.
		* - lcSpI,lcSpE,lcSpM [opc] son los SUFIJOS de los stored p. para
		*   "Insertar", "Eliminar", "Modificar" respectivamente 
		* - si se omiten, asume esos mismos nombres
		* - lcCodAcc: 'IME' Indica si quiere Insertar, Modificar ó Eliminar. Si es vacío 
		*			realiza las tres acciones.
		* - Si Ok retorna '' 
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp, This.idTemp)
			.Actualizar(This.Res, This.NomTabla, lcSpI, lcSpE, lcSpM, lcCodAcc)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return Iif(This.IsOk, '', NULL)
	EndFunc 

	*===================================================================
	Protected Function ProcEjecutar( lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Invoca a un stored procedure genérico con los parámetros especificados
		* (hasta ocho, además de los "universales"). 
		* - Si se requieren más usar el objeto Cmd y su coleccion de param.
		* - lcSp [REQUERIDO] es el SUFIJO (sin guion) del stored p. a invocar
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			If Not .Execute(lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
					lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc 

	*===================================================================
	Protected Function ProcEjecutarRet( lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
	    * Igual a ProcEjecutar, pero no devuelve .T./.F. sino:
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			lcRet = .ExecuteRet(lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
				lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc 


	*///////////////////////////////////////////////////////////////////
	*
	*	Otros métodos de uso interno (auxiliares)
	*
	*===================================================================
	Proc Init( loGlobal, loRes, lcCaller)
		* Si se especifica un Res existente (ya creado por otro objeto)
		* le asigna ese, en caso contrario se crea un Res propio.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 
		If Not DoDefault( loGlobal, lcCaller)
			Return .F.
		EndIf 
		If Empty(This.NomTabla)
			This.NomTabla = This.NomEntidad
		EndIf
		If Vartype(loRes)#'O' && si no se recibió lo crea
			loRes = This.Global.GetResource()
			This.ResPropio = loRes
		EndIf 
		This.Res = loRes
		
		Return .t.
	Endproc

	*==============================================================
	Protected Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Res = Null  && no lo creó => no le invoca Release
		If not IsNull(This.ResPropio)
			This.ResPropio.Release   && creado para este objeto ==> invoca a Release
			This.ResPropio = Null
		EndIf 
		DoDefault()
	Endproc

	*===================================================================
	Proc XmlToRes( lcXml, lcTables)
		* Carga datos recibidos en el resource
		* El parametro opcional lcTables (lista separada por comas, puede ser "-")
		* restringe cuáles tablas se cargan en el Res.
		* Si se omite el parametro incluye todas
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not This.Res.Load( lcXml, .f., lcTables)
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			Return .F.
		EndIf 
		Return .t.
	Endproc

	*===================================================================
	Proc CrearNuevaEnt( lcNomEnt, loRes)
		* - Crea otra entidad (de la misma aplicacion) por su nombre 
		* - La entidad creada NO comparte el Res con la que la creó
		* - Puede especificarse un resource (opcional) para que use ese.
		* - No incluir el prefijo Biz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Pcount()>=2
			Return This.Global.GetBizEnt( "Biz"+lcNomEnt, loRes)
		Else
			Return This.Global.GetBizEnt( "Biz"+lcNomEnt)
		EndIf 
	EndProc

	*===================================================================
	Function InvocarT(lcMethod,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
	* Invoca a un método transaccional de la misma clase, pasando por TDispatcher
	* Especificar el método incluyendo el prefijo t_
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnCantPar, lcStrPar, loTDispatcher, lcResult, loErr, lcOnErr, lc
		Local loContextManager

		*-- Si es Windows 2000 uso los proyectos LIB para entrar en transaccion
		*-- sino para XP o 2003 usa el ContextManager
		If Os(1) == "Windows 5.00"
			*-- verifica que no intente volver a entrar desde un metodo t_
			If This.Global.EsInvocacionT
				This.Err.SetNew(,"El componente ya está invocado en TDispatcher")
			EndIf

			*-- instancia TDispatcher
			If This.IsOk 
				If This.Global.EsModoPrg  
					do ("..\"+This.Global.AppDesarrollo+"\Progs\SetLibs.Prg")
					loTDispatcher = createobject("CTDispatcher", This.Global.AppDesarrollo)
				Else
					lc = Lower(_Vfp.ServerName)
					If Not This.Global.EsDllUnica 
						lc = Strtran(lc,"biz.dll","lib.dll")
					EndIf 
					loTDispatcher = This.Err.Eval('createobject("'+JustStem(lc)+'.TDispatcher")')
				EndIf 
			EndIf
			
			*-- arma string de parámetros e invoca
			If This.IsOk 
				lnCantPar = pcount()-1
				lcStrPar = ""
				If lnCantPar > 0
					For ln=1 to lnCantPar
						lcStrPar = lcStrPar+",lvP"+Transform(ln)
					Next 
				EndIf
				lcOnErr = On("Error")
				*--  invoca
				PRIVATE  pnCantErr, paVecErr
				Dimension paVecErr[1,7]
				pnCantErr = 0
				If This.Global.EsModoPrg
					On Error
				Else 
					On Error pnCantErr = AError(paVecErr)
				EndIf 
				lcResult = loTDispatcher.Invocar( This.Global.Terminal,;
					This.Global.CombinarInfoReqFormats(This.Global.ReqFormats,.T.),This.IdTemp,;
					This.MsgBts,This.Class,lcMethod &lcStrPar)
				On ERROR &lcOnErr
				loTDispatcher = Null   && no invocar a Release!!! porque es stateless

				*-- recupera info error
				Do Case
				
				*-- run-time error en la ejecución
				Case pnCantErr > 0
					This.Err.SetNew( Iif(IsNull(paVecErr[1,7]) or paVecErr[1,7]=0,-1,paVecErr[1,7]);
							,paVecErr[1,3],paVecErr[1,4],;
						This.Class+"."+lcMethod)
				
				*-- error retornado en lcResult (XML)
				Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
					loErr = CreateObject("Err")
					If not Empty(This.Global.LogErrFile)
						loErr.SetLogErr(This.Global.LogErrFile)
					EndIf 
					With CreateObject("CGenXml")
						.XmlToObject( Substr(lcResult,2),loErr)
						If .lError
							This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
						Else
							This.Err.SetFrom( loErr, loErr.Value)
						EndIf
					EndWith  
				EndCase
			EndIf
		Else
			*-- verifica que no intente volver a entrar desde un metodo t_
			If This.Global.EsInvocacionT
				This.Err.SetNew(,"El componente ya está invocado en TDispatcher")
			EndIf

			loErr = CreateObject("Err")
			If Not This.Global.EsModoPrg
				*-- crea el objeto ContextManager para abrir transaccion
				If This.IsOk
					loContextManager = loErr.Eval("CreateObject('ContextManager.CtxBuilder')")
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
					EndIf
				EndIf
			
				If This.IsOk
					*-- crea el contexto transaccional
					loErr.Do("lvP1.EnterContext(" + Transform(This.TransactionConfig) + ", " + Transform(This.TransactionIsolationLevel) + ", " + Transform(This.TransactionTimeout) + ")", loContextManager)
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
					EndIf
				EndIf
			EndIf

			*-- instancia TDispatcher
			If This.IsOk
				If This.Global.EsModoPrg
					Do ("..\" + This.Global.AppDesarrollo + "\Progs\SetLibs.Prg")
					loTDispatcher = CreateObject("CTDispatcher", This.Global.AppDesarrollo)
				Else
					loTDispatcher = CreateObject("CTDispatcher")
				EndIf
			EndIf
			
			*-- arma string de parámetros e invoca
			If This.IsOk 
				lnCantPar = pcount()-1
				lcStrPar = ""
				If lnCantPar > 0
					For ln=1 to lnCantPar
						lcStrPar = lcStrPar+",lvP"+Transform(ln)
					Next 
				EndIf
				lcOnErr = On("Error")
				*--  invoca
				PRIVATE  pnCantErr, paVecErr
				Dimension paVecErr[1,7]
				pnCantErr = 0
				If This.Global.EsModoPrg
					On Error
				Else 
					On Error pnCantErr = AError(paVecErr)
				EndIf 
				lcResult = loTDispatcher.Invocar( This.Global.Terminal,;
					This.Global.CombinarInfoReqFormats(This.Global.ReqFormats,.T.),This.IdTemp,;
					This.MsgBts,This.Class,lcMethod &lcStrPar)
				On ERROR &lcOnErr
				loTDispatcher = Null   && no invocar a Release!!! porque es stateless

				*-- recupera info error
				Do Case
					*-- run-time error en la ejecución
					Case pnCantErr > 0
						This.Err.SetNew( Iif(IsNull(paVecErr[1,7]) or paVecErr[1,7]=0,-1,paVecErr[1,7]);
								,paVecErr[1,3],paVecErr[1,4],;
							This.Class+"."+lcMethod)
				
					*-- error retornado en lcResult (XML)
					Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
						If not Empty(This.Global.LogErrFile)
							loErr.SetLogErr(This.Global.LogErrFile)
						EndIf 
						With CreateObject("CGenXml")
							.XmlToObject( Substr(lcResult,2),loErr)
							If .lError
								This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
							Else
								This.Err.SetFrom( loErr, loErr.Value)
							EndIf
						EndWith  
				EndCase
			EndIf

			*-- Hago Commit o Rollback segun si finalizo todo correctamente o no
			If Not This.Global.EsModoPrg
				If Vartype(loContextManager) == 'O'
					If This.IsOk
						loErr.Do("lvP1.Commit()", loContextManager)
						If loErr.Value <> 0
							This.Err.SetFrom(loErr, loErr.Value)
						EndIf
					Else
						loErr.Do("lvP1.Abort()", loContextManager)
						If loErr.Value <> 0
							This.Err.SetFrom(loErr, loErr.Value)
						EndIf
					EndIf
					*-- Siempre hago LeaveContext
					loErr.Do("lvP1.LeaveContext()", loContextManager)
					If loErr.Value <> 0
						*-- Si venia con error antes de ejecutar el LeaveContext dejo ese error, sino es porque dio Transaction Timeout
						If This.Err.Value = 0
							This.Err.SetNew( , "Tiempo de espera para la transacción finalizado (Transaction Timeout)" + Chr(13) + Chr(10) + loErr.Msg)
						EndIf
					EndIf
				EndIf
			EndIf
			loContextManager = null
		EndIf
		loErr = null

		Return Iif(This.IsOk, lcResult, Null)
	EndFunc

*GL*		*===================================================================
*GL*		Function InvocarT(lcMethod,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
*GL*		* Invoca a un método transaccional de la misma clase, pasando por TDispatcher
*GL*		* Especificar el método incluyendo el prefijo t_
*GL*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*GL*			local ln, lnCantPar, lcStrPar, loTDispatcher, lcResult, loErr, lcOnErr, lc

*GL*			*-- verifica que no intente volver a entrar desde un metodo t_
*GL*			If This.Global.EsInvocacionT
*GL*				This.Err.SetNew(,"El componente ya está invocado en TDispatcher")
*GL*			EndIf

*GL*			*-- instancia TDispatcher
*GL*			If This.IsOk 
*GL*				If This.Global.EsModoPrg  
*GL*					do ("..\"+This.Global.AppDesarrollo+"\Progs\SetLibs.Prg")
*GL*					loTDispatcher = createobject("CTDispatcher", This.Global.AppDesarrollo)
*GL*				Else
*GL*					lc = Lower(_Vfp.ServerName)
*GL*					If Not This.Global.EsDllUnica 
*GL*						lc = Strtran(lc,"biz.dll","lib.dll")
*GL*					EndIf 
*GL*					loTDispatcher = This.Err.Eval('createobject("'+JustStem(lc)+'.TDispatcher")')
*GL*				EndIf 
*GL*			EndIf
*GL*			
*GL*			*-- arma string de parámetros e invoca
*GL*			If This.IsOk 
*GL*				lnCantPar = pcount()-1
*GL*				lcStrPar = ""
*GL*				If lnCantPar > 0
*GL*					For ln=1 to lnCantPar
*GL*						lcStrPar = lcStrPar+",lvP"+Transform(ln)
*GL*					Next 
*GL*				EndIf
*GL*				lcOnErr = On("Error")
*GL*				*--  invoca
*GL*				PRIVATE  pnCantErr, paVecErr
*GL*				Dimension paVecErr[1,7]
*GL*				pnCantErr = 0
*GL*				If This.Global.EsModoPrg
*GL*					On Error
*GL*				Else 
*GL*					On Error pnCantErr = AError(paVecErr)
*GL*				EndIf 
*GL*				lcResult = loTDispatcher.Invocar( This.Global.Terminal,;
*GL*					This.Global.CombinarInfoReqFormats(This.Global.ReqFormats,.T.),This.IdTemp,;
*GL*					This.MsgBts,This.Class,lcMethod &lcStrPar)
*GL*				On ERROR &lcOnErr
*GL*				loTDispatcher = Null   && no invocar a Release!!! porque es stateless

*GL*				*-- recupera info error
*GL*				Do Case
*GL*				
*GL*				*-- run-time error en la ejecución
*GL*				Case pnCantErr > 0
*GL*					This.Err.SetNew( Iif(IsNull(paVecErr[1,7]) or paVecErr[1,7]=0,-1,paVecErr[1,7]);
*GL*							,paVecErr[1,3],paVecErr[1,4],;
*GL*						This.Class+"."+lcMethod)
*GL*				
*GL*				*-- error retornado en lcResult (XML)
*GL*				Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
*GL*					loErr = CreateObject("Err")
*GL*					If not Empty(This.Global.LogErrFile)
*GL*						loErr.SetLogErr(This.Global.LogErrFile)
*GL*					EndIf 
*GL*					With CreateObject("CGenXml")
*GL*						.XmlToObject( Substr(lcResult,2),loErr)
*GL*						If .lError
*GL*							This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
*GL*						Else
*GL*							This.Err.SetFrom( loErr, loErr.Value)
*GL*						EndIf
*GL*					EndWith  
*GL*				EndCase
*GL*			EndIf
*GL*			Return Iif(This.IsOk, lcResult, Null)
*GL*			
*GL*		EndFunc

	*===================================================================
	Function InvocarOtraApp(lvRes, lcApp,lcClase,lcMethod,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
	* Instancia a un objeto (COM) de otra aplicacion y clase, e invoca
	* al método especificado.
	* Ej. lcRet = This.InvocarOtraApp( , "MNL", "CC", "TraerNombre", lnIdb)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnCantPar, lcStrPar, loCom, lcXmlErr, lcResult, loErr
		Local lcReqFormats, loRes, lcOnErr, llLogTransit

		*-- preparacion
		This.Err.Reset
		lcReqFormats = Iif(Vartype(lvRes)='C', lvRes, "")
		loRes =Iif(Vartype(lvRes)='O', lvRes, Null)

		*-- verifica tipo de formato a solicitar para cargar el resource
		If not IsNull(loRes)
			If not loRes.HasTablesStruct()
				*-- necesita info estructura: determina el formato
				If loRes.DefaultTableType = 'R'  && RS ADO
					lcReqFormats = 'DS.ADO'  && datos y estructura en formato ADO
				Else
					lcReqFormats = 'DS.FOX,DS.ADO'  && lista de opciones válidas
				Endif
			Else
				*-- no necesita info estructura: determina el formato
				If loRes.DefaultTableType = 'R'  && RS ADO
					lcReqFormats = 'DS.ADO'  && igual requiere ADO completo!
				Else
					lcReqFormats = 'TS.ATT,TS.ELE'  && lista de opciones válidas
				Endif
			Endif
		Endif

		*-- instancia el objeto
		If This.IsOk 
			If This.Global.EsModoPrg
				loCom = This.Global.PxyCreateObject(lcApp,lcClase)
				If not This.Global.IsOk
					This.Err.SetFrom( This.Global.Err, This.Global.Err.Value)
				EndIf 
			Else
				If This.Global.UsaCustomLoader
					Local loComUtil, lcProgId
			
					loComUtil = This.Err.Eval('CreateObject("COMUtil.CustomLoader")')
					If This.IsOk
						lcProgId = lcApp + 'Biz.' + lcClase
						loCom = This.Err.Eval('lvP1.GetObject("' + lcProgId + '")', loComUtil)
					EndIf
					loComUtil = null
				Else
					loCom = This.Err.Eval('CreateObject("'+lcApp+'Biz.'+lcClase+'")')
				EndIf
			EndIf 
		EndIf
		
		*-- arma string de parámetros e invoca
		If This.IsOk 
			lnCantPar = pcount()-4
			lcStrPar = ""
			If lnCantPar > 0
				For ln=1 to lnCantPar
					lcStrPar = lcStrPar+",lvP"+Transform(ln)
				Next 
			EndIf

			llLogTransit = This.Global.LogObjOtras=='*' or Upper(lcApp)$This.Global.LogObjOtras
			lcOnErr = On("Error")
			*--  invoca
			PRIVATE  pnCantErr, paVecErr
			Dimension paVecErr[1,7]
			pnCantErr = 0
			On Error pnCantErr = AError(paVecErr)
			lcResult = loCom.&lcMethod.( '', This.Global.Terminal, ;
				This.Global.CombinarInfoReqFormats(lcReqFormats, llLogTransit)  &lcStrPar)
			On ERROR &lcOnErr
			loCom = Null   && no invocar a Release!!! porque es stateless

			*-- recupera info error
			Do Case
			
			*-- run-time error en la ejecución
			Case pnCantErr > 0
				This.Err.SetNew( Nvl(paVecErr[1,7],paVecErr[1,1]),paVecErr[1,3],paVecErr[1,4],;
					lcClase+"."+lcMethod)
			
			*-- error retornado en lcResult (XML)
			Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
				loErr = CreateObject("Err")
				If not Empty(This.Global.LogErrFile)
					loErr.SetLogErr(This.Global.LogErrFile)
				EndIf 
				With CreateObject("CGenXml")
					.XmlToObject( Substr(lcResult,2),loErr)
					If .lError
						This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+lcXmlErr)
					Else
						This.Err.SetFrom( loErr, loErr.Value)
					EndIf
				EndWith  
			EndCase
		EndIf

		*-- si especificó un resource, lo carga con el string retornado
		If This.IsOk and not IsNull(loRes)
			If not loRes.Load( lcResult)
				This.Err.SetFrom( loRes.Err, loRes.Err.Value)
			Else
				lcResult = ''
			EndIf 
		Endif

		Return Iif(This.IsOk, lcResult, Null)
	EndFunc
	*===================================================================
	Function InvocarWebSvc(lcUrlIniKey, lcSOAPAction, lvP1)
	* Instancia a un Web Service.
	* Ej. lcRet = This.InvocarWebSvc("Promociones", lcSOAPAction, loRequest)
	* Ej. .INI: [WebServices]
	*			Promociones = "http://D095SRTEC110/MotorPromociones/Promociones.asmx"
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCantPar, lcUrl, lcEnvelope, lcReturn, lcReturnEnvelope, lcErrorSOAP, lcErrorCodeSOAP
		Local lcEnvelopeNodeName, lcBodyNodeName, lcFirstChildBaseName, lcFirstChildPrefix
		Local loApi, loRequest, loSB, loNode
		Local loHTTP, loReturn, loBody
		Local lnIndex

		lcReturn = ""
		lnCantPar = Pcount()
		
		loApi = CreateObject("wwApi")
		lcUrl = loApi.GetProfileString(This.Global.PathIni, "WebServices", lcUrlIniKey)
		loApi = Null
		
		If IsNull(lcUrl) Or Empty(lcUrl)
			This.Err.SetNew(-1, "Error al llamar WebService, no existe la entrada en el .INI.")
		EndIf
		
		*-- Validate parameters
		If This.IsOk
			If lnCantPar = 3
				If Vartype(lvP1) = "O"
					*-- Controla si el parametro es de tipo XMLDOM
					If Type("lvP1.NodeType") = "N"
						loRequest = lvP1
					Else
						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
					EndIf
				Else
					This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
				EndIf
			EndIf
		EndIf
		
		If This.IsOk
			*-- Create the SOAP Envelope
			loSB = CreateObject("cStringBuilder")
			loSB.Append("<?xml version='1.0' encoding='utf-8'?>")
			loSB.Append("<soap:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/'>")
			loSB.Append("<soap:Body>")
			If lnCantPar = 3			
				loSB.Append(loRequest.xml)
			EndIf
			loSB.Append("</soap:Body></soap:Envelope>")
			lcEnvelope = loSB.GetString()
			loSB = Null
	        
			*-- Create ServerXMLHTTP object
			loHTTP = This.Err.Eval("CreateObject('MSXML2.ServerXMLHTTP')")
		EndIf
		
		If This.IsOk
			*-- Set Timeouts
			This.Err.Do("lvP1.setTimeouts(150000, 150000, 150000, 150000)", loHTTP)
		EndIf
		
		If This.IsOk
			*-- Initializes the request
			This.Err.Do("lvP1.open('POST', lvP2, .F.)", loHTTP, lcUrl)
		EndIf
		
		If This.IsOk
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('Content-Type', 'text/xml; charset=utf-8')", loHTTP)
		EndIf
		
		If This.IsOk And Not IsNull(lcSOAPAction) And Not Empty(lcSOAPAction)
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('SOAPAction', lvP2)", loHTTP, lcSOAPAction)
		EndIf
		
		If This.IsOk
			*-- Make the SOAP call
			This.Err.Do("lvP1.send(lvP2)", loHTTP, lcEnvelope)
		EndIf
		
		If This.IsOk
			*-- Get the return envelope
			lcReturnEnvelope = This.Err.Eval("lvP1.responseText", loHTTP)
			If This.IsOk And Not "http://schemas.xmlsoap.org/soap/envelope/" $ lcReturnEnvelope
				This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
			EndIf
		EndIf
		
		If This.IsOk
			*-- Create DOMDocument object
			loReturn = This.Err.Eval("CreateObject('MSXML2.DOMDocument')")
			
			*-- Load the return envelope into a DOM
			If This.IsOk And This.Err.Eval("lvP1.loadXML(lvP2)", loReturn, lcReturnEnvelope)
				lcEnvelopeNodeName = loReturn.documentElement.nodeName
				
				*-- Search Body
				If loReturn.documentElement.hasChildNodes() = .T.
					For lnIndex = 0 To loReturn.documentElement.childNodes.length
						If ":Body" $ loReturn.documentElement.childNodes(lnIndex).nodeName
							loBody = loReturn.documentElement.childNodes(lnIndex)
							lcBodyNodeName = loReturn.documentElement.childNodes(lnIndex).nodeName
							Exit
						EndIf
					EndFor
					If Empty(lcBodyNodeName)
						This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
					EndIf
				EndIf
				
				If This.IsOk
					lcReturn = This.Err.Eval("lvP1.selectSingleNode('" + lcEnvelopeNodeName + "/" + lcBodyNodeName + "').firstChild.xml", loReturn)
				EndIf
				
				If This.IsOk
					*-- Check Errors
					lcFirstChildBaseName = loBody.firstChild.baseName
					lcFirstChildPrefix = loBody.firstChild.prefix
					If lcFirstChildBaseName == "Fault"
						lcErrorSOAP = This.Err.Eval("lvP1.selectSingleNode('//faultstring').text", loReturn)
						If This.IsOk And Not Empty(lcErrorSOAP)
							This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
						Else
							This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
						EndIf
					Else
						If "ReturnCode" $ lcReturn
							If Empty(lcFirstChildPrefix)
								lcErrorCodeSOAP = This.Err.Eval("lvP1.selectSingleNode('//ReturnCode').text", loReturn)
							Else
								lcErrorCodeSOAP = This.Err.Eval("lvP1.selectSingleNode('//" + lcFirstChildPrefix + ":ReturnCode').text", loReturn)
							EndIf
							If This.IsOk
								If lcErrorCodeSOAP != "0"
									If Empty(lcFirstChildPrefix)
										loNode = loReturn.selectSingleNode("//ReturnMessage")
									Else
										loNode = loReturn.selectSingleNode("//" + lcFirstChildPrefix + ":ReturnMessage")
									EndIf
									If IsNull(loNode)
										If Empty(lcFirstChildPrefix)
											loNode = loReturn.selectSingleNode("//Message")
										Else
											loNode = loReturn.selectSingleNode("//" + lcFirstChildPrefix + ":Message")
										EndIf
										If IsNull(loNode)
											This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
										Else
											lcErrorSOAP = loNode.text
											This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
										EndIf
									Else
										lcErrorSOAP = loNode.text
										This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
									EndIf
								EndIf
							EndIf
						EndIf
					EndIf
				Else
					This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
				EndIf
			Else
				This.Err.SetNew(-1, "Error al invocar WebService: " + lcUrl)
			EndIf
		EndIf
		
		loNode = Null
		loReturn = Null
		loHTTP = Null
    	
		Return Iif(This.IsOk, lcReturn, Null)
	EndFunc
	*===================================================================


*GL*		*===================================================================
*GL*		Function InvocarWebSvc(lcUrlIniKey, lcOperation, lvP1)
*GL*		* Instancia a un Web Service.
*GL*		* Ej. lcRet = This.InvocarWebSvc("MotorPromociones", "GetAuthors", "")
*GL*		* Ej. .ini: [WebServices]
*GL*		*			Promociones = "http://D095SRTEC110/MotorPromociones/Promociones.asmx"
*GL*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*GL*			Local loSoap, loResponse, loDOM, loApi, loAuxReq
*GL*			Local lcXML, lcUrl, lcWSDL, lnCantPar
*GL*			
*GL*			*-- Preparacion
*GL*			lcXML = ""
*GL*			lnCantPar = Pcount()
*GL*			
*GL*			loApi = CreateObject("wwApi")
*GL*			lcUrl = loApi.GetProfileString(This.Global.PathIni, "WebServices", lcUrlIniKey)
*GL*			loApi = null
*GL*			lcWSDL = lcUrl + "?WSDL"
*GL*			
*GL*			If IsNull(lcUrl) Or Empty(lcUrl)
*GL*				This.Err.SetNew(-1, "Error al llamar WebService, no existe la entrada en el .INI.")
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				If lnCantPar = 3
*GL*					If Vartype(lvP1) = "O"
*GL*						*-- Controla si el parametro es de tipo XMLDOM
*GL*						If Type("lvP1.NodeType") = "N"
*GL*							loAuxReq = lvP1
*GL*						Else
*GL*							This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*						EndIf
*GL*					Else
*GL*						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*					EndIf
*GL*				EndIf
*GL*			EndIf

*GL*			If This.IsOk
*GL*				*-- Crea el objeto y se conecta al WS para obtener el WSDL
*GL*				loSoap = This.Err.Eval("CreateObject('wwSoap')")
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				This.Err.Do("lvP1.cMethodNameSpace = 'sgc'", loSoap)
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				This.Err.Do("lvP1.ParseServiceWSDL(lvP2)", loSoap, lcWSDL)
*GL*				If This.IsOk And loSoap.lError
*GL*					This.Err.SetNew(-1, "Error al llamar WebService: " + lcUrl + " - " + lcOperation + Chr(13) + Chr(10) + loSoap.cErrorMsg)
*GL*				EndIf
*GL*			EndIf

*GL*			If This.IsOk And lnCantPar = 3
*GL*				This.Err.Do("lvP1.AddParameter('param', lvP2, 'xmldomdocument')", loSoap, loAuxReq)
*GL*			EndIf

*GL*			If This.IsOk
*GL*				loResponse = This.Err.Eval("lvP1.CallWSDLMethod(lvP2)", loSoap, lcOperation)
*GL*				If This.IsOk And loSoap.lError
*GL*					This.Err.SetNew(-1, "Error al llamar WebService: " + lcUrl + " - " + lcOperation + Chr(13) + Chr(10) + loSoap.cErrorMsg)
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			*-- Carga el response como XMLDOM
*GL*			If This.IsOk
*GL*				lcXML = This.Err.Eval("lvP1.Xml", loResponse)
*GL*			EndIf
*GL*			
*GL*			If Vartype(loSoap) = "O"
*GL*				loSoap.oHttp = null
*GL*				loSoap.oSDL = null
*GL*				loSoap.oWSDLMethod = null
*GL*			EndIf
*GL*			loSoap = Null
*GL*			loDOM = Null
*GL*			loResponse = Null
*GL*			
*GL*			Return Iif(This.IsOk, lcXML, Null)
*GL*		EndFunc
*GL*		*===================================================================
	
*GL*		*===================================================================
*GL*		Function InvocarWebSvc(lcUrlIniKey, lcOperation, lvP1)
*GL*		* Instancia a un Web Service.
*GL*		* Ej. lcRet = This.InvocarWebSvc("MotorPromociones", "GetAuthors", "")
*GL*		* Ej. .ini: [WebServices]
*GL*		*			Promociones = "http://D095SRTEC110/MotorPromociones/Promociones.asmx"
*GL*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*GL*			Local loSoap, loResponse, loDOM
*GL*			Local lcFaultCode, lcFaultString, lcXML
*GL*			Local loApi, lcUrl
*GL*			Local lnCantPar, lcAuxReq
*GL*			
*GL*			*-- Preparacion
*GL*			lcFaultCode = ""
*GL*			lcFaultString = ""
*GL*			lcXML = ""
*GL*			lnCantPar = Pcount()
*GL*			
*GL*			loApi = CreateObject("wwApi")
*GL*			lcUrl = loApi.GetProfileString(This.Global.PathIni, "WebServices", lcUrlIniKey)
*GL*			loApi = null
*GL*			
*GL*			If IsNull(lcUrl) Or Empty(lcUrl)
*GL*				This.Err.SetNew(-1, "Error al llamar WebService, no existe la entrada en el .INI.")
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				If lnCantPar = 3
*GL*					If Vartype(lvP1) = "O"
*GL*						*-- Controla si el parametro es de tipo XMLDOM
*GL*						If Type("lvP1.NodeType") = "N"
*GL*							lcAuxReq = lvP1.xml
*GL*						Else
*GL*							This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*						EndIf
*GL*					Else
*GL*						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*					EndIf
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				*-- Crea el objeto y se conecta al WS para obtener el WSDL
*GL*				loSoap = This.Err.Eval("CreateObject('MSSOAP.SoapClient30')")
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				This.Err.Do("lvP1.MSSoapInit(lvP2)", loSoap, lcUrl + "?WSDL")
*GL*			EndIf
*GL*			
*GL*			*-- Ejecuta la operacion
*GL*			If This.IsOk
*GL*				If lnCantPar = 3
*GL*					loResponse = This.Err.Eval("lvP1." + lcOperation + "(lvP2)", loSoap, lcAuxReq)
*GL*				Else
*GL*					loResponse = This.Err.Eval("lvP1." + lcOperation + "()", loSoap)
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			*-- Verifica si se produjo algun error
*GL*			If This.IsOk
*GL*				lcFaultCode = This.Err.Eval("lvP1.FaultCode", loSoap)
*GL*				If This.IsOk And lcFaultCode != ""
*GL*					lcFaultString = This.Err.Eval("lvP1.FaultString", loSoap)
*GL*					This.Err.SetNew(-1, "Error al llamar WebService: " + lcUrl + " - " + lcOperation + Chr(13) + Chr(10) + lcFaultCode + " - " + lcFaultString)
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			*-- Carga el response como XMLDOM
*GL*			If This.IsOk
*GL*				loDOM = This.Err.Eval("lvP1.Item(0).ParentNode", loResponse)
*GL*			EndIf
*GL*			
*GL*			*-- Obtiene el string del XML
*GL*			If This.IsOk
*GL*				lcXML = This.Err.Eval("lvP1.Xml", loDOM)
*GL*			EndIf
*GL*			
*GL*			loDOM = Null
*GL*			loResponse = Null
*GL*			loSoap = Null
*GL*			
*GL*			Return Iif(This.IsOk, lcXML, Null)
*GL*		EndFunc
*GL*		*===================================================================

	Func HttpRequest(lcURL, lcHTTPMethod, loHeaders, lcBody)
		External ARRAY loHeaders
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Envia una request HTTP a la URL indicada
		* Se debe especificar verbo HTTP, opcionalmente un array de headers
		* y para aquellos métodos que lo soporten, un Body.
		* El array de headers debe definirse como "Dimension loHeaders[n,2] AS String", siendo n
		* la cantidad de headers a especificarse.
		* Ejemplo: loHeaders[1,1] = 'Content-Type'
		*		   loHeaders[1,2] = 'application/x-www-form-urlencoded'
		* Se debe invocar de la siguiente manera: .HttpRequest(lcUrl, lcHTTPMethod, @loHeaders, lcBody)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		* Valido que se reciban los parámetros obligatorios	
		If Vartype(lcURL) # "C" OR Empty(lcURL)
			This.Err.SetNew(-1, "Debe especificar una URL")
		ENDIF
	
		If Vartype(lcHTTPMethod) # "C" OR Empty(lcHTTPMethod)
			This.Err.SetNew(-1, "Debe especificar un método HTTP")
		ENDIF
		
		If lcHTTPMethod # "GET" AND lcHTTPMethod # "POST" AND lcHTTPMethod # "PUT" AND lcHTTPMethod # "DELETE"
			This.Err.SetNew(-1, "El método HTTP especificado no es soportado")
		Endif
		
		* Se crea el objeto XMLHTTP
		If This.IsOk
			loHttp = This.Err.Eval("CREATEOBJECT('MSXML2.ServerXMLHTTP')")
			
			IF(VarType(loHttp) <> 'O')
				This.Err.SetNew(-1, "Error al crear objeto ServerXMLHTTP")
			EndIf
		EndIf
			
		* Tiempos de Timeout Resolve, Connect, Send, Receive
		If This.IsOk
			This.Err.Do("lvP1.setTimeouts(150000, 150000, 150000, 150000)", loHttp)
		EndIf
		
		* Se crea el comando a ejecutar
		If This.IsOk
			lcCmd = "lvP1.open('" + lcHTTPMethod + "', lvP2, .F.)"
		EndIf
		
		* Se inicializa el request
		If This.IsOk
			This.Err.Do(lcCmd, loHttp, lcUrl)
		EndIf

		* Se setean Headers
		If This.IsOk
			If(Vartype(loHeaders) == 'C' AND Alen(loHeaders) > 0)			
				For i = 1 TO Alen(loHeaders,1)
					IF(!Empty(loHeaders[i,1]))
						loCmd = 'This.Err.Do("lvP1.setRequestHeader(' + Chr(39) + loHeaders[i,1] + Chr(39) + ', lvP2)", loHttp, ' + Chr(39) +  loHeaders[i,2] + Chr(39) + ')'
						&loCmd
					Endif
				EndFor
			Endif
		EndIf
		
		* Se envía la request
		If This.IsOk
			If !Empty(lcBody)
				This.Err.Do("lvP1.send(lvP2)", loHttp, lcBody)
			Else
				This.Err.Do("lvP1.send()", loHttp, '')
			Endif
		EndIf
		
		* Se evalua codigo de respuesta
		If This.IsOk
			lnResponseCode = This.Err.Eval("lvP1.status", loHTTP)
			
			Do CASE 
				Case (lnResponseCode >= 100 AND lnResponseCode <= 399)
					lcResult = This.Err.Eval("lvP1.responseText", loHttp)
				Case (lnResponseCode >= 400)
					This.Err.SetNew(-1, loHttp.responseText)
			EndCase
		Endif
		
		Return Iif(This.IsOk, lcResult, Null)
	EndFunc

EndDefine

**************************************************************************************
Define class CBizEntSimple as CBizEnt
	* CBizEntSimple: Clase base de entidades simples
	**********************************************************************************

	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos i_    (interfaz pública a traves de wrappers)
	*
	*===================================================================
	Function i_Listar( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Listar( lvClave1, lvClave2, lvClave3, lvClave4)
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc

	*===================================================================
	Function i_Leer( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una entidad existente (UN registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Leer( lvClave1, lvClave2, lvClave3, lvClave4)
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc

	*===================================================================
	Function i_Nuevo()
		* Devuelve una entidad nueva (campos en blanco o con valores default)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Nuevo()
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc

	*===================================================================
	Function i_Insertar( lcXml)
		* Inserta la entidad cuyos datos (no updategram) se especifican
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		lcRet = Null
		If This.AutoGenerarMsgBts  && validacion
			This.Err.SetNew( , "No puede generarse mensaje para BizTalk en una entidad simple")
		EndIf 
		If This.IsOk
			This.XmlToRes( lcXml)
		Endif
		
		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 
		*-- realiza la accion
		If This.IsOk 
			lcRet = This.Insertar()
		EndIf 
		
		Return lcRet
	Endfunc

	*===================================================================
	Function i_Modificar( lcXml)
		* Modifica la entidad cuyos datos (no updategram) se especifican
		* (un solo registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet

		lcRet = Null
		If This.AutoGenerarMsgBts  && validacion
			This.Err.SetNew( , "No puede generarse mensaje para BizTalk en una entidad simple")
		EndIf 
		If This.IsOk
			This.XmlToRes( lcXml)
		Endif

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValModi)
		EndIf 
		*-- realiza la accion
		If This.IsOk 
			lcRet = This.Modificar()
		EndIf 
		
		Return lcRet
	Endfunc

	*===================================================================
	Function i_Eliminar(lvClave1, lvClave2, lvClave3, lvClave4)
		* Elimina una entidad por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Eliminar(lvClave1, lvClave2, lvClave3, lvClave4)
		Return ''
	Endfunc

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	Function Validar( lnTipoVal)
		* [HOOK] No hace nada; poner código en las entidades concretas:
		* - Si los datos no son válidos debe poner informacion en This.Err
		*   y ADEMAS retornar .F.  (es conveniente retornar siempre This.IsOk)
		* - Acceder a los datos mediante loRs = This.Res.GetRs(This.NomTabla)
		* En entidades simples y principales, lnTipoVal puede ser:
		*   beTipoValInse: el registro va a ser insertado
		*   lnTipoValModi: el registro va a ser modificado
		*   (no se utiliza el valor NULL en la clase BizEntSimple)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return .T.
	EndFunc

	*===================================================================
	Function Insertar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Inserta la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcInsertar()
	EndFunc
	
	*===================================================================
	Function Modificar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Modifica la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza Actualizar
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcModificar()
	EndFunc
	
	*===================================================================

EndDefine

**************************************************************************************
Define class CBizEntCompl as CBizEnt
	* CBizEntCompl: Clase base de subclases para entidades complejas
	**********************************************************************************

	* Array de nombres de las subentidades POSIBLES
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE Biz.... concreta
	* No incluir el prefijo "Biz" en el nombre
	Protected NomSubEnt[1]
	NomSubEnt[1] = ""

	* Si en esta propiedad se asigna uno o más nombres de entidades (sep.por comas),
	* la func. PrepararSubEnt() incluye esas en la lista aunque no existan en el resource
	* NOTA: deben existir en el vector NomSubEnt
	ForzarSubEnt = ""

    * Identificador de manliba, indica si el objeto graba en manliba o no 
	UsaManliba = .F.   && ESTA PROPIEDAD ESTA EN MODO DE DESARROLLO NO 
					   && NO ESTA DISPONIBLE TODAVIA !!!!!!!!!!! (OJO)
	
	Protected DataServerMAN  && servidor y database (p/buscar en Ini) MANLIBA
	DataServerMAN = "" 
	Protected PrefijoSpMAN  && prefijo de los SP en MANLIBA 
	PrefijoSpMAN = "" 

	CampoIdInterno = "" && Propiedad que contiene el nombre del campo de la clave 
						&& de la Entidad Principal y subEntidades ...
						
	IdInterno = Null && Propiedad que contiene la clave ...


	* Propiedades de uso interno
	Protected SubEnt[1]
	SubEnt[1] = NULL			&& subentidades cargadas por PrepararSubEnt()
	Protected SubEntCount   
	SubEntCount = 0				&& cantidad de subentidades cargadas

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	Function Validar( lnTipoVal)
		* [BASE] Puede agregarsele funcionalidad en las entidades concretas
		* (invocar a DODEFAULT dentro del codigo)
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al correspondiente método Validar de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		* - Nótese que si lnTipoVal=beTipoValModi (Modificar), al invocar a sus 
		*   subentidades debe especificar lnTipoVal=NULL (Actualizar)
		* Funcionalidad:
		* - Si los datos no son válidos debe poner informacion en This.Err
		*   y ADEMAS retornar .F.  (es conveniente retornar siempre This.IsOk)
		* - Acceder a los datos mediante loRs = This.Res.GetRs(This.NomTabla)
		* En entidades simples y principales, lnTipoVal puede ser:
		*   beTipoValInse: el registro va a ser insertado
		*   beTipoValModi: el registro va a ser modificado
		* En subentidades, ademas de estos valores se puede recibir NULL 
		* (actualizar) que indica 'obtener TipoVal del EditMode de cada reg.'. 
		* Usar en estos casos la expresion:  Nvl(lnTipoVal, loRs.EditMode)
		* y compararla con beTipoValInse, beTipoValModi (o cero=sin cambios)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
		
		*-- itera invocando al mismo método en las Subentidades
		If This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Validar( Iif(lnTipoVal=beTipoValModi, NULL, lnTipoVal))
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function PrepGuardar( lnTipoVal)
		* Invocado despues del método Validar (ver su descripción y parámetros)
		* en la etapa no transaccional, para preparar la posterior grabación.
		* (USADO PARA ENTIDADES QUE REQUIERAN GRABACION PREVIA EN TABLAS TEMP.)
		* Por default no hace nada, puede colocarse código cuando se requiere.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
		
		*-- itera invocando al mismo método en las Subentidades
		If This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.PrepGuardar( Iif(lnTipoVal=beTipoValModi, NULL, lnTipoVal))
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function PrepGuardarMAN(lnTipoVal)
		* Prepara y realiza algunas validaciones para poder grabar en MANLIBA ...
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- Controlo que la propiedad este completa ...
		If Empty(This.CampoIdInterno)
			This.Err.SetNew( -1, "No se puede asignar el Id Interno de la entidad", "Falta asignar la Propiedad CampoIdInterno")
			Return .F.
		EndIf

		If Empty(This.DataServerMan)
			This.Err.SetNew( -1,  "No se puede obtener el Id Temporal", "Falta asignar la Propiedad DataServerMan")
			Return .F.
		EndIf		
		
		If Empty(This.PrefijoSpMan)
			This.Err.SetNew( -1, "No se puede obtener el Id Temporal", "Falta asignar la Propiedad PrefijoSpMan")
			Return .F.
		EndIf		

		*-- Elimina todos los datos de Manliba para un IdTemp determinado (Siempre)...
		This.EliminarTmp()
		
	EndFunc
	

	*===================================================================
	Function Revalidar( lnTipoVal)
		* Equivalente al método Validar (ver su descripción y parámetros)
		* pero invocado dentro de una transaccion para aquellas validaciones
		* que requieren bloqueo de los datos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
		
		*-- itera invocando al mismo método en las Subentidades
		If This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Revalidar( Iif(lnTipoVal=beTipoValModi, NULL, lnTipoVal))
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function Insertar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Inserta la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al correspondiente método Insertar de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet

		*-- procesa para el objeto actual
		lcRet = This.ProcInsertar()
		
		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Insertar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc

	*===================================================================
	Function InsertarReal(lcMetodo)
		* Se encarga de insertar las subentidades 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet

		*-- Si el parametro esta vacio asume como default el metodo INSERTAR
		If(Vartype(lcMetodo) == 'L')
			This.ProcInsertar()
		Else
			*-- procesa para el objeto actual
			This.ProcEjecutar(lcMetodo, This.IdTemp)
		EndIf
		
		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.InsertarReal("InsertarReal")
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, '', NULL)
	EndFunc
	
	*===================================================================
	Function Modificar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Modifica la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza Actualizar
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al método ACTUALIZAR de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet

		*-- procesa para el objeto actual
		lcRet = This.ProcModificar()
		
		*-- itera invocando al método ACTUALIZAR en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Actualizar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc

	*===================================================================
	Function ModificarReal(lcMetodo)
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Modifica la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza Actualizar
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al método ACTUALIZAR de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet
		
		*-- Si el parametro esta vacio asume como default el metodo INSERTAR
		If(Vartype(lcMetodo) == 'L')
			This.ProcModificar()
		Else
			*-- procesa para el objeto actual
			This.ProcEjecutar(lcMetodo, This.IdTemp)
		EndIf
		
		*-- itera invocando al método ACTUALIZAR en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.ModificarReal("ModificarReal")
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, '', NULL)
	EndFunc
	
	*===================================================================
	Function Actualizar()
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- Realiza las eliminaciones
		This.ActEliminar()
		
		*-- Realiza las Inserciones y modificaciones
		If This.IsOk
			This.ActInsMod()
		EndIf

		Return Iif(This.IsOk, '', NULL)

	EndFunc

	*===================================================================
	Function ActEliminar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar SP diferentes
		* ELIMINA todos los regs. del Rs correspondiente a eliminados.
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al correspondiente método Eliminar de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt

		*-- Realiza las eliminaciones
		If This.IsOk and This.SubEntCount > 0
			*-- itera invocando al mismo método en las Subentidades
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActEliminar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf

		If This.IsOk
			*-- procesa para el objeto actual
			This.ProcActualizar( , , ,'E')				
		EndIf

		Return Iif(This.IsOk, '', NULL)
	EndFunc
	
	*===================================================================	
	Function ActInsMod()
		* [STANDARD] Puede reemplazarse, por ej. para especificar SP diferentes
		* INSERTA y/o MODIFICA en la base de datos el/los registros 
		* del Rs Ado CON CAMBIOS PENDIENTES (segun su EditMode)
		* Este procedimiento se usa para ACTUALIZAR (A,B,M) UNO O MUCHOS regs.
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al correspondiente método Insertar de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
	
		*-- procesa para el objeto actual
		This.ProcActualizar( , , ,'IM')

		*-- Realiza las Inserciones y Modificaciones
		If This.IsOk and This.SubEntCount > 0
			*-- itera invocando al mismo método en las Subentidades
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActInsMod()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf 
		
		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*===================================================================
	
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Otros métodos de uso interno (auxiliares)
	*
	*===================================================================
	Proc PrepararSubEnt( lcCuales, llNoRecurs)
		* Prepara la lista de subentidades (SubEnt[])
		* - lcCuales [OPC]: puede especificarse '*' (todas) o uno o más
		*   nombre/s de subent. separados por coma. 
		*   Si se omite incluye las subentidades que se encuentren como 
		*   tablas (con el mismo nombre, sin "Biz") en el resource,
		*   más las que opcionalmente se hayan definido en ForzarSubEnt
		* - llNoRecurs [OPC] especificar .T. si se quiere evitar que invoque
		*   recursivamente al mismo método en las subentidades
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local ln, lnCantNom, lcNom, lcNom2, lcForzar, loSubEnt
		
		lnCantNom = Alen(This.NomSubEnt)
		Dimension This.SubEnt[Alen(This.NomSubEnt)]
		This.SubEntCount = 0

		If Empty(lcCuales)		
			lcCuales = ''
		Else
			If !(lcCuales = '*')
				lcCuales = ","+lcCuales+","
			EndIf
		EndIf		
		
		lcForzar = ","+Alltrim(This.ForzarSubEnt)+","
		*-- recorre lista de nombres
		For ln = 1 to lnCantNom
			lcNom = This.NomSubEnt[ ln]
			lcNom2 = ","+lcNom+","
			If Empty(lcNom)
				Exit 
			EndIf 
			*-- si corresponde lo incluye
			If (Empty(lcCuales) and (This.Res.IsTable( lcNom) or Atc(lcNom2,lcForzar) > 0)) ;
					or lcCuales='*' or Atc(lcNom2,lcCuales) > 0
				This.SubEntCount = This.SubEntCount + 1
				loSubEnt = This.CrearSubEnt( lcNom)
				*-- Si usa manliba ....
				If This.UsaManliba
					*-- Recupero el IDTEMP en caso de estar vacio
					If (Empty(This.IdTemp) Or IsNull(This.IdTemp))
						If !This.ObtenerIdTemp()
							Return .F.
						EndIf
					EndIf
					*-- Si corresponde Propaga propiedades de la cabecera ...
					loSubEnt.idTemp = This.IdTemp
					loSubEnt.UsaManliba = This.UsaManliba
					loSubEnt.CampoIdInterno = This.CampoIdInterno
				EndIf
				This.SubEnt[ This.SubEntCount] = loSubEnt				
				*-- si corresponde invoca recursivamente
				If not llNoRecurs and loSubEnt.HayNomSubEnt()
					loSubEnt.PrepararSubEnt( lcCuales)
				EndIf 
			EndIf
		Next
		If This.SubEntCount > 0  && ajusta tamaño para usar For..Each
			Dimension This.SubEnt[ This.SubEntCount]
		EndIf 
		Return .t.
	EndProc
	
	*===================================================================
	Function AsignaId(lnId, lcNomCampoID, llSoloCabecera)
	*- Asigna un Id (lnId) a la Entidad y sus Subentidades correspondientes en el
	*- nombre de campo indicado por lcNomCampoID
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
	*-- llSoloCabecera indica si solo se asigna el Id a la cabecera
		Local loRsEntidad, loSubEnt

		*-- Recorro cada entidad reemplazando cada campo
		If This.Res.IsTable(This.NomEntidad)
			loRsEntidad = This.Res.GetRs(This.NomEntidad)
			*--Primero verifico que tenga algún registro.
			If loRsEntidad.RecordCount > 0
				loRsEntidad.MoveFirst
				Do While !loRsEntidad.Eof
					loRsEntidad.Fields(lcNomCampoID).Value = lnId
					loRsEntidad.MoveNext
				EndDo
			EndIf
			If loRsEntidad.RecordCount > 0
				loRsEntidad.MoveFirst
			EndIf
		EndIf

		*-- itera invocando al mismo método en las Subentidades
		If Not(llSoloCabecera) And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignaId(lnId, lcNomCampoID)
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return This.IsOk

	EndFunc
	
	*===================================================================
	Proc CrearSubEnt( lcNomSubEnt)
		* Crea una subentidad por su nombre (omitir prefijo Biz)
		* y la prepara con informacion de la entidad actual (Res, Global, etc)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Return This.Global.GetBizEnt( "Biz"+lcNomSubEnt, This.Res)
	EndProc
	
	*===================================================================
	Function HayNomSubEnt( )
		*  Retorna .T. si hay al menos un nombre cargado
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return not Empty(This.NomSubEnt[1])
	EndFunc
	*===================================================================
	Function ObtenerIdTemp( )
	    * - Obtiene y asigna en la propiedad This.IdTemp una clave única 
	    *   (integer) para ser usada en tablas temporarias 
	    * - Retorna .T. si Ok, .F. si error (asigna objeto Err)
	    * - Si se lo invoca en la etapa NO transaccional, el valor obtenido
	    *   es TRANSFERIDO internamente en la invocación al método transaccional
	    *   es decir que puede utilizarse en la etapa transaccional (NO invocar
	    *   nuevamente al método porque retornaría otro valor distinto!!!)
	    * - Se garantiza su unicidad.. hasta pasado un período "largo" de tiempo
	    *   (al menos varios dias) en que puede reciclarse la numeración empezando
	    *   nuevamente de cero.
		* - En el .Ini de la aplicacion Biz debe estar mapeada la database MAN (Manliba)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.Global.GetCmd( "MAN", "MANBizEnt_")
			If Not .Execute( "ObtenerIdTemp")
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				This.IdTemp = .AdoCmd.Parameters.Item( beCantParSpUniv+1).Value
			Endif
		EndWith
		Return This.IsOk
	EndProc
	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		If PemStatus(This,"SubEnt",5)
			For ln = 1 to This.SubEntCount
				If not IsNull(This.SubEnt[ ln]) 
					This.SubEnt[ ln].Release
					This.SubEnt[ ln] = null
				EndIf 
			Next
		EndIf
		DoDefault()
	Endproc
	*===================================================================
EndDefine
**************************************************************************************
Define class CBizEntPpal as CBizEntCompl
	* CBizEntPpal: Clase base de entidades principales
	**********************************************************************************
	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos i_    (interfaz pública a traves de wrappers)
	*
	*===================================================================
	*==============================================================
	Function i_Listar( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Listar( lvClave1, lvClave2, lvClave3, lvClave4)
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc

	*===================================================================
	Function i_Leer( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve una entidad existente (UN registro) sin subentidades
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Leer( lvClave1, lvClave2, lvClave3, lvClave4)
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc

	*===================================================================
	Function i_Nuevo()
		* Devuelve una entidad nueva (campos en blanco o con valores default)
		* sin subentidades
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Nuevo()
			Return This.Res.Save()
		EndIf 
		Return Null
	EndFunc
	
	*===================================================================	
	Function i_PrepararInsertarExt( lcXml)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Prepara la Inserción de la entidad cuyos datos (no updategram) se 
		* especifican.
		* Utilizado para invocar SIN TRANSACCION desde i_Insertar de otras
		* entidades.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlRes
		
		*-- prepara datos y subentidades
		This.XmlToRes( lcXml)

		*-- valida
		If This.IsOk 
			This.PrepararInsertarExt( This.Res)
		EndIf 

		*-- Levanta el Res modificado como Xml
		If This.IsOk
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXmlRes = This.Res.Save(This.NomEntidad,'*')
		EndIf
		
		*-- Retorna Res modificado
		Return Iif(This.IsOk, lcXmlRes, Null)
	EndFunc

	*===================================================================	
	Function PrepararInsertarExt( loRes)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Prepara la Inserción de la entidad cuyos datos (no updategram) se 
		* especifican.
		* Utilizado para invocar SIN TRANSACCION desde i_Insertar de otras
		* entidades.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlRes
		
		*-- si se invocó directamente desde otra entidad, reemplazar el Res
		This.Res = loRes
		
		*-- prepara subentidades
		If This.IsOk
			This.PrepararSubEnt()
		EndIf

		*-- valida
		If This.IsOk 
			This.Validar(beTipoValInse)
		EndIf

		*-- Para recuperar el IdInterno ...	
		If This.IsOk
			This.ObtieneyReemplazaIdInterno()
		EndIf

		*-- Metodos default de cualquier insertar 
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf		

		*-- prepara para guardar (Insercion en temp.)
		If This.IsOk 
			This.PrepGuardarMAN(beTipoValInse)
		EndIf 
		
		*-- Realiza la accion
		If This.IsOk 
			This.InsertarTmp()
		EndIf 

		*-- conserva IdTemp en el Res para recuperarlo despues
		If This.IsOk 
			This.Res.AddXmlTextNode( "IdTemp", Transform(This.IdTemp))
		EndIf 
		
		*-- Retorna resultado
		Return This.IsOk
	EndFunc
	
	
	*===================================================================
	Function i_Insertar( lcXml)
		* Inserta la entidad cuyos datos (no updategram) se especifican
		* (uno o más registros)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcResult
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 
		*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtieneyReemplazaIdInterno()
		EndIf
		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 
		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf
		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf
		*-- invoca al componente transaccional y retorna
		If This.IsOk
			lcResult = This.InvocarT("t_Insertar", lcXml)
		EndIf
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		Return Iif(This.IsOk, lcResult, Null)
	EndFunc

	*===================================================================			
	Function i_InsertarExt( lcXml)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Realiza la Inserción de la entidad cuyos datos (no updategram) se 
		* especifican.
		* Utilizado para invocar EN TRANSACCION desde t_Insertar ó t_Modificar
		* de otras entidades.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		Local lc

		*-- Carga datos al Res
		This.XmlToRes( lcXml)
		
		*-- obtiene IdTemp del XML obtenido
		If This.IsOk
			lc = This.Res.GetXmlTextNode( "IdTemp")
			If not This.Res.IsOk
				This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			Else
				This.IdTemp = Val(lc)
			EndIf 
		EndIf
		
		*-- Invoca al Insertar
		If This.IsOk
			lcRet = This.InsertarExt( This.Res)
		EndIf

		*-- Retorna lcRet
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc
	
	*===================================================================
	Function InsertarExt(loRes)
	*- Inserta los datos en tablas reales
	*- Invocado desde otros módulos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		This.Res = loRes
				
		*-- Prepara datos y subentidades
		This.PrepararSubEnt()
		
		*-- Llama al metodo para grabar en las tablas reales ...
		If This.IsOk
			lcRet = This.InsertarReal()
			If This.IsOk
				This.PostInsertarReal()
			EndIf
		EndIf
		*-- Retorna 
		Return Iif(This.IsOk,lcRet,Null)
	EndFunc
	
	*===================================================================
	Function InsertarTmp()
	* Recorre los detalles de la entidad principal para 
	* insertarlos temporalmente en manliba ...
	*-------------------------------------------------------------------
		Local loSubEnt
		
		*-- Itera invocando al mismo método en las Subentidades
		If This.IsOk
			If This.SubEntCount > 0
				For Each loSubEnt In This.SubEnt
					loSubEnt.InsertarTmpSubEnt()
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				Next
			EndIf
		EndIf

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function i_Modificar( lcXml)
		* Modifica la entidad cuyos datos (no updategram) se especifican
		* (un solo registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcResult
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		*-- valida
		If This.IsOk 
			This.Validar( beTipoValModi)
		EndIf 
		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValModi)
		EndIf 
		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "U")
		EndIf
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValModi)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.ModificarTmp()
			EndIf
		EndIf
		*-- invoca al componente transaccional y retorna
		If This.IsOk 
			lcResult = This.InvocarT("t_Modificar", lcXml)
		EndIf 
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf
		
		Return Iif(This.IsOk, lcResult, Null)
	EndFunc

	*===================================================================		
	Function ModificarTmp()
	* Recorre los detalles de la entidad principal para 
	* actualizar los temporalmente en manliba ...
	*-------------------------------------------------------------------
	
		Local loSubEnt, lcRet		

		*-- itera invocando al método ACTUALIZARTMP en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActualizarTmp()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc
	
	*===================================================================
	Function i_Eliminar( lvClave1, lvClave2, lvClave3, lvClave4)
		* [BASE] Puede agregarsele validación en las entidades concretas
		* (invocar a DODEFAULT despues de validar)
		* Elimina una entidad principal (y sus subentidades) por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.InvocarT("t_Eliminar", lvClave1, lvClave2, lvClave3, lvClave4)
	EndFunc
	
	*===================================================================
	Function EliminarTmp()
	*- Elimina todos los datos de Manliba para un IdTemp determinado una
	*- vez realizada la grabación ...
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 	
		Local loSubEnt
		
		*-- Itera invocando al mismo método en las Subentidades
		If This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				If Vartype(loSubEnt) # 'O'
					This.Err.SetNew( , "Objeto loSubEnt es de tipo "+vartype(loSubEnt)+" y valor "+Transform(loSubEnt))
					Exit
				Else
					loSubEnt.EliminarTmpSubEnt()
					If not loSubEnt.IsOk and This.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				EndIf
			Next
		EndIf

		Return This.IsOk	
	
	EndFunc
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos t_    (transaccionales)
	*
	*===================================================================
	Function t_Insertar( lcXml)
		* Inserta la entidad cuyos datos (no updategram) se especifican
		* (uno o más registros)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet

		lcRet = Null
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		*-- realiza la accion
		If This.IsOk
			*-- Según grabe en Manliba, llama a dos métodos diferentes.
			If This.UsaManliba
				lcRet = This.InsertarReal()
				If This.IsOk
					This.PostInsertarReal()
				EndIf
			Else
				lcRet = This.Insertar()
			EndIf
		EndIf 
		Return lcRet
	EndFunc
	
	*===================================================================
	Function t_Modificar( lcXml)
		* Modifica la entidad cuyos datos (no updategram) se especifican
		* (un solo registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		
		lcRet = Null
		
		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 
		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValModi)
		EndIf 
		*-- realiza la accion
		If This.IsOk 
			If This.UsaManliba
				lcRet = This.ModificarReal()
				If This.IsOk
					This.PostModificarReal()
				EndIf
			Else
				lcRet = This.Modificar()
			EndIf
		EndIf 
		
		Return lcRet
	Endfunc

	*===================================================================
	Function t_Eliminar( lvClave1, lvClave2, lvClave3, lvClave4)
		* [BASE] Puede agregarsele validación en las entidades concretas
		* (invocar a DODEFAULT despues de validar)
		* Elimina una entidad principal (y sus subentidades) por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Eliminar(lvClave1, lvClave2, lvClave3, lvClave4)
		Return ''
	Endfunc

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	*===================================================================
	Function ObtenerNro(lvClave1, lvClave2, lvClave3, lvClave4, lvClave5, lvClave6, lvClave7, lvClave8)
    * - Obtiene el Id Interno de la operación que se trate
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcNro
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			lcNro = .ExecuteRet( "ObtenerNro", lvClave1, lvClave2, lvClave3, lvClave4, lvClave5, lvClave6, lvClave7, lvClave8)
			If not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		EndWith
		Return Iif(This.IsOk,lcNro,'')
		
	EndFunc

	*===================================================================
	Function ObtieneyReemplazaIdInterno()
	*-- Obtiene Id Interno de la entidad y reemplaza cada detalle
	*-- Se creo un metodo aparte para no llenar de código al i_insertar ...
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Controlo que la propiedad este completa ...
		If Empty(This.CampoIdInterno)
			This.Err.SetNew( -1, "No se puede asignar el Id Interno de la entidad", "Falta asignar la Propiedad CampoIdInterno")
			Return .F.
		EndIf
	
		*-- Obtiene Id Interno de la entidad ... llama a un metodo (Hook) para
		*-- que debe obtener el Id en cada cabecera ...
		If This.IsOk
			This.ObtenerIdInterno()
		EndIf
		
		*-- Pone el IdInterno a cada Subentidad
		If This.IsOk 
			This.AsignaId( This.IdInterno, Alltrim(This.CampoIdInterno))
		EndIf

		Return Iif(This.IsOk,'', null)
	EndFunc	
	*===================================================================
	Function ObtenerIdInterno()
	*-- Obtiene Id Interno de la entidad
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*-- Utilizar a partir de este modelo en cada clase para obtener el Nro Interno 
	*-- del comprobante y asignarlo a la propiedad IdInterno para pasarlo a la etapa
	*-- transaccional
	
*!*			Local loRsEntidad, lnIdb, lnIdContador

*!*			loRsEntidad = This.Res.GetRs(This.NOMENTIDAD)
*!*			If (loRsEntidad.RecordCount > 0)
*!*				loRsEntidad.MoveFirst
*!*				*--Obtiene clave para obtener el id interno del comprobante
*!*				lnIdb = loRsEntidad.Fields("Idb").Value

*!*				*-- Nro de Contador
*!*				lnIdContador = 2
*!*				This.IdInterno = This.ObtenerNro(lnIdContador, lnIdb)
*!*			EndIf


		Return This.IsOk
	EndFunc

	*===================================================================
	Function PostInsertarReal()
		*-- Realiza todas las operaciones posteriores a la inserción
		*-- para la grabacion en tablas temporales ...
	EndFunc

	*===================================================================
	Function PostModificarReal()
		*-- Realiza todas las operaciones posteriores a la Modificación
		*-- para la grabacion en tablas temporales ...		
	EndFunc
	
	*===================================================================
	Function GenerarMsgBtsFromTables( lcXml, lcSufijo, lcAccion)
		* Genera el mensaje para BizTalk a partir de las tablas en el resource
		* IMPORTANTE: solo en entidades principales, porque debe ser transaccional
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc, loErr, lcBizObjTag, lcQPathName
		Local loInput
		Local loMap as MSXML2.FreeThreadedDOMDocument
		Local loTempl as MSXML2.XSLTemplate
		Local loProc as MSXML2.IXSLProcessor
		Local loStm as ADODB.Stream

		*-- prepara		
		*lcQPathName = This.Global.GetProfileString( Iif(this.UsarBts2004, "BIZTALK2004", "BIZTALK"), "QPathName")
		lcQPathName = This.Global.GetProfileString(Iif(This.UsarBtsFile, "BIZTALKFILE", Iif(This.UsarBts2004, "BIZTALK2004", "BIZTALK")), "QPathName")
		If IsNull(lcQPathName) or Empty(lcQPathName)  && vacio o ausente: no generar mensajes
			Return .f.
		EndIf 
		loErr = CreateObject("Err")
		lcBizObjTag = This.Global.NomApp+"-";
			+iif(empty(This.NomEntidadBts),This.NomEntidad,This.NomEntidadBts);
			+" "+lcSufijo+" SGC"

		*-- carga documento Input (XML)
		If This.IsOk
			loInput = CreateObjectXmlDom()
			loInput.loadXml( lcXml)
			If loInput.parseError.errorCode # 0
				This.Err.SetNew( , loInput.parseError.reason)
			Endif 
		EndIf 
		
		*-- carga documento Map (XSL)
		If This.IsOk
			loMap = CreateObject("MSXML2.FreeThreadedDOMDocument.3.0")
			lc = "GeneralBiz\Other\BtsMap"+Iif(lcAccion='U','Upda','Inse')+".xsl"
			loMap.loadXml( FileToStr(lc))
			If loMap.parseError.errorCode # 0
				This.Err.SetNew( , loMap.parseError.reason)
			Endif 
		EndIf 

		*-- prepara el Processor a partir del XSL
		If This.IsOk
			loTempl = CreateObject("MSXML2.XSLTemplate.3.0")
			loTempl.stylesheet = loMap
			loProc = loTempl.createProcessor()
		EndIf 

		*-- aplica la transformación 
		*-- y pasa datos a un string sin perdida de caracteres especiales
		If This.IsOk
			loProc.input = loInput
			loStm = CreateObject("ADODB.Stream")
			loStm.Open()
			*loStm.WriteText(Iif(This.UsarBts2004,"BTS2004","BTS-OLD")) && indica que param. usar del INI
			loStm.WriteText(Iif(This.UsarBtsFile, "BTSFILE", Iif(This.UsarBts2004, "BTS2004", "BTS-OLD"))) && indica que param. usar del INI
			loStm.WriteText(Iif(This.ComprimirMsgBts,"(Z)","(N)")) && indica si va comprimido o normal
			loProc.output = loStm
			loProc.addParameter( "BizObjTag", lcBizObjTag)
			loProc.addParameter( "RootTag", Strtran(lcBizObjTag," ","_"))
			loProc.addParameter( "Action", lcAccion)
			If not loErr.Do("lvP1.transform", loProc)
				This.Err.SetFrom( loErr, loErr.Value)
			Else
				loStm.Position = 0
				This.MsgBts = loStm.ReadText()
				loStm.Close
			EndIf 
		EndIf
		loErr = Null
		loInput = Null
		loMap = Null
		loTempl = Null
		loProc = Null
		loStm = Null
		
		Return This.IsOk
	Endfunc

	*===================================================================
	Function GenerarMsgBtsFromXml( loDoc, lcSufijo)
		* Genera el mensaje para BizTalk a partir de los nodos en el XML recibido
		* IMPORTANTE: solo en entidades principales, porque debe ser transaccional
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc, loErr, lcBizObjTag, lcQPathName
		Local loMap as MSXML2.FreeThreadedDOMDocument
		Local loTempl as MSXML2.XSLTemplate
		Local loProc as MSXML2.IXSLProcessor
		Local loStm as ADODB.Stream

		*-- prepara		
		*lcQPathName = This.Global.GetProfileString( Iif(this.UsarBts2004, "BIZTALK2004", "BIZTALK"), "QPathName")
		lcQPathName = This.Global.GetProfileString(Iif(This.UsarBtsFile, "BIZTALKFILE", Iif(This.UsarBts2004, "BIZTALK2004", "BIZTALK")), "QPathName")
		If IsNull(lcQPathName) or Empty(lcQPathName)  && vacio o ausente: no generar mensajes
			Return .f.
		EndIf 
		loErr = CreateObject("Err")
		lcBizObjTag = This.Global.NomApp+"-";
			+iif(empty(This.NomEntidadBts),This.NomEntidad,This.NomEntidadBts);
			+" "+lcSufijo+" SGC"

		*-- carga documento Map (XSL)
		If This.IsOk
			loMap = CreateObject("MSXML2.FreeThreadedDOMDocument.3.0")
			lc = "GeneralBiz\Other\BtsMapGen.xsl"
			loMap.loadXml( FileToStr(lc))
			If loMap.parseError.errorCode # 0
				This.Err.SetNew( , loMap.parseError.reason)
			Endif 
		EndIf 

		*-- prepara el Processor a partir del XSL
		If This.IsOk
			loTempl = CreateObject("MSXML2.XSLTemplate.3.0")
			loTempl.stylesheet = loMap
			loProc = loTempl.createProcessor()
		EndIf 

		*-- aplica la transformación 
		*-- y pasa datos a un string sin perdida de caracteres especiales
		If This.IsOk
			loProc.input = loDoc
			loStm = CreateObject("ADODB.Stream")
			loStm.Open()
			*loStm.WriteText(Iif(This.UsarBts2004,"BTS2004","BTS-OLD")) && indica que param. usar del INI
			loStm.WriteText(Iif(This.UsarBtsFile, "BTSFILE", Iif(This.UsarBts2004, "BTS2004", "BTS-OLD"))) && indica que param. usar del INI
			loStm.WriteText(Iif(This.ComprimirMsgBts,"(Z)","(N)")) && indica si va comprimido o normal
			loProc.output = loStm
			loProc.addParameter( "BizObjTag", lcBizObjTag)
			loProc.addParameter( "RootTag", Strtran(lcBizObjTag," ","_"))
			If not loErr.Do("lvP1.transform", loProc)
				This.Err.SetFrom( loErr, loErr.Value)
			Else
				loStm.Position = 0
				This.MsgBts = loStm.ReadText()
				loStm.Close
			EndIf 
		EndIf
		loErr = Null
		loMap = Null
		loTempl = Null
		loProc = Null
		loStm = Null
		
		Return This.IsOk
	EndFunc
	
	*===================================================================
	Protected Function ReplaceFieldBts( lcTables, lcField, lvValue)
		* Guarda info en un vector interno, para posteriormente
		* reemplazar esos campos en el mensaje a BizTalk
		* Ej:   This.ReplaceFieldBts( "*", "IdCliente", lcRet)  && en cualquier tabla
		*       This.ReplaceFieldBts( "Cliente", "IdCliente", lcRet)  && solo en una
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		ln = This.ReplaceFieldsBtsCount + 1
		If ln <= Alen(This.ReplaceFieldsBts,1)
			This.ReplaceFieldsBts[ ln, 1] = lcTables
			This.ReplaceFieldsBts[ ln, 2] = lcField
			This.ReplaceFieldsBts[ ln, 3] = lvValue
			This.ReplaceFieldsBtsCount = ln
		EndIf 
		
	Endfunc

	*===================================================================
	Function DoReplaceFieldsBts( lcMsgBts)
		* Lee el mensaje XML para BTS y, con la informacion de los vectores internos, 
		* reemplaza los campos correspondientes por su nuevo valor.
		* Retorna el objeto XML ya parseado (si hay reemplazos y todo Ok)
		* Retorna Null si no hay reemplazos asignados, o bien hay error
		* NOTA: se invoca desde el wrapper TDispatcher
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lcField, lcTables, lvValue, lc
		Local loXml as MSXML2.IXMLDOMDocument2
		Local loNodeList as MSXML2.IXMLDOMNodeList
		Local loAttr as MSXML2.IXMLDOMAttribute
		
		
		If This.ReplaceFieldsBtsCount = 0
			Return Null
		EndIf 
		loXml = CreateObjectXmlDom()
		loXml.loadXML( lcMsgBts)
		If loXml.parseError.errorCode # 0
			This.Err.SetNew(, "Error en parsing de mensaje XML para BizTalk:" ;
				+Chr(13)+loXml.parseError.reason;
				+Chr(13)+'en "'+Left(loXml.parseError.srcText,80)+'"')
			Return Null
		EndIf 
		
		For ln = 1 to This.ReplaceFieldsBtsCount
			lcTables = This.ReplaceFieldsBts[ ln, 1]
			lcField = This.ReplaceFieldsBts[ ln, 2]
			lvValue = This.ReplaceFieldsBts[ ln, 3]
			lc = "SGC-Envelope/Body/*/Tables/"+lcTables+"/xml/rs:data/z:row/@"+Proper(lcField)
			loNodeList = loXml.selectNodes( lc)
			If loNodeList.length = 0
				lc = "SGC-Envelope/Body/*/Tables/"+lcTables+"/xml/rs:data/z:row/@"+Lower(lcField)
				loNodeList = loXml.selectNodes( lc)
				If loNodeList.length = 0
					This.Err.SetNew(, "Error en ReplaceFieldsBts: no existe campo "+lcField+" en tabla "+lcTables)
					Return Null
				Else
					For each loAttr in loNodeList
						loAttr.nodeValue = lvValue 
					Next
				EndIf
			Else
				For each loAttr in loNodeList
					loAttr.nodeValue = lvValue 
				Next
			EndIf 
		Next
		Return loXml
		
	Endfunc

EndDefine

**************************************************************************************
Define class CBizSubEnt as CBizEntCompl
	* CBizSubEnt: Clase base de subentidades 
	**********************************************************************************

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	Function NuevoV()
		* Devuelve una entidad nueva, vacía (sólo estructura)
		* Usar Nuevo si se desea recibir el registro en blanco o c/valores default
		* IMPORTANTE: si se invoca a este método base y luego se modifican
		* datos del recordset, DEBE invocarse nuevamente a .UpdateBatch
		* para que "consolide" las modif. antes de que se realize el Res.Save
		* NOTA: Invocar a Nuevo 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcLeer( "LeerN", Null)
	Endfunc

	*===================================================================
	Function NuevoCM()
		* Devuelve una entidad nueva, vacía (sólo estructura)
		* Usar Nuevo si se desea recibir el registro en blanco o c/valores default
		* IMPORTANTE: si se invoca a este método base y luego se modifican
		* datos del recordset, DEBE invocarse nuevamente a .UpdateBatch
		* para que "consolide" las modif. antes de que se realize el Res.Save
		* NOTA: Invocar a Nuevo 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcLeer( , Null,Null,Null)

	Endfunc

	*===================================================================
	Function InsertarTmpSubEnt()
	* Graba en MANLLIBA los detalles ...
	* Cambia el nombre de el DataServer y PrefijoSP para
	* que llame a los SP de MANLIBA ...
	*-------------------------------------------------
		Local loSubEnt

		With This.Global.GetDsc( This.ClaseDsc, This.DataServerMan, This.PrefijoSpMan, This.idTemp)
			.Insertar(This.Res, This.NomTabla, "Insertar")
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith

		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.InsertarTmpSubEnt()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf

		Return Iif(This.IsOk, '', NULL)
	EndFunc
	
	*===================================================================
	Function EliminarTmpSubEnt()
	* Elimina de MANLLIBA los detalles ...
	* Cambia el nombre de el DataServer y PrefijoSP para
	* que llame a los SP de MANLIBA ...
	*----------------------------------
		Local loSubEnt, llFlag
		With This.Global.GetCmd( This.DataServerMan, This.PrefijoSpMan)
			If Not .Execute("EliminarTmp" , This.IdTemp)
				llFlag = .T.
				If Empty(This.err.Value)
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					This.Err.SetNew(-1, Alltrim(This.Err.Msg) + ' - ' + Alltrim(.Err.Msg))
				EndIf
			EndIf
		EndWith
		
		*-- itera invocando al mismo método en las Subentidades
		If Not(llFlag) and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.EliminarTmpSubEnt()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		
		Return This.IsOk
	EndFunc
	
	*===================================================================	
	Function ActualizarTmp()
	* Graba en MANLLIBA los detalles ...
	* Cambia el nombre de el DataServer y PrefijoSP para
	* que llame a los SP de MANLIBA ...
	*-------------------------------------------------
		Local lcOldDataServer, lcOldPrefijoSp
		lcOldDataServer = This.DataServer
		lcOldPrefijoSp = This.PrefijoSP

		*--Cambio Temporalmente para que apunte a Manliba
		This.DataServer = This.DataServerMan
		This.PrefijoSP = This.PrefijoSpMan

		This.Actualizar()
		
		*--Vuelvo al original
		This.DataServer = lcOldDataServer
		This.PrefijoSP = lcOldPrefijoSp
	EndFunc 

	

EndDefine

**************************************************************************************
Define class CBizDetalleEnt as CBizSubEnt
	* CBizDetalleEnt: Clase base de subentidades tipo detalle
	**********************************************************************************
	ClaseDsc = "DscEntMult"

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones de negocios
	*
	*===================================================================
	Function LeerN( lvClave1, lvClave2, lvClave3, lvClave4)
		* Devuelve los N registros una entidad existente tipo detalle
		* que corresponden a la cabecera especificada por clave
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If IsNull( lvClave1)  && es un error tratar de leer sin clave. Usar Nuevo()
			This.Err.SetNew( , "Clave inválida para leer los datos", This.Class)
			Return .F.
		Endif
		Return This.ProcLeer( "LeerN", lvClave1, lvClave2, lvClave3, lvClave4)
	Endfunc

	*===================================================================

Enddefine

**************************************************************************************
