* CCmd.Prg
* Clase CCmd (Comandos para acceso a motor de datos)
* y sus subclases CCmdSql (Sql Server) y CCmdOra (Oracle)

#include "GeneralBiz\Libs\GenBiz.H"
#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.h"


**************************************************************************************
Define Class CCmd as CBiz
**************************************************************************************

	AdoCmd = NULL
	AdoConn = NULL

	* Propiedades auxiliares
	Protected DBInfo
	DBInfo = NULL
	Protected PrefijoSp
	PrefijoSp = ""
	Protected NombreSp
	NombreSp = ""

	TimeoutCmd = 0 && Time Out de cada Obj. Command en seg:
		* 0 (default) - toma un valor establecido, actualmente 150 segs.
		* (-1) - se adopta un tiempo indefinido (para casos excepcionales)
		* o cualquier otro valor entre 0 y el máximo permitido (300)
		* NOTA: el valor default utilizado es el que se asigna en CGlobalSvr.DefaultTimeout
		
	Reintento = 2  && Cantidad de reintentos solo si corre en Producción, 0(cero) = no reintentar
	RsLockType = adLockBatchOptimistic 	&& modificable para pruebas de ADO
	RsCacheSize = 200					&& modificable para pruebas de ADO

*GL*		IsolationLevel = "" && se hereda de cGlobalSvr, puede modificarse antes del Prepare
	
	*==============================================================
	Proc Init( loGlobal, loDBInfo, lcPrefijoSp, lcCaller)
		* Inicializa el objeto. 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 
		If not DoDefault(loGlobal,lcCaller)
			Return .f.
		EndIf 
		This.DBInfo = loDBInfo
		This.PrefijoSp = lcPrefijoSp
*GL*			If loGlobal.EsTransaccional 
*GL*				This.IsolationLevel = loGlobal.IsolationLevel
*GL*			ENDIF
		Return .t.
	Endproc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Reset  && primero cierra conexion, etc. 
		This.DBInfo = Null  && no lo creó => no le invoca Release
		DoDefault()
	Endproc

	*==============================================================
	Proc Reset( )
		* Reset del objeto (libera objeto Command, cierra todo)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loErr
		
		If not IsNull(This.AdoCmd)
			This.AdoCmd = Null
		EndIf
		If not IsNull(This.AdoConn)
			If This.AdoConn.State = adStateOpen Then
				This.AdoConn.Close
			Else 
				If This.AdoConn.State <> adStateClosed Then
					loErr = CreateObject("Err")
					loErr.Do("lvP1.Close()", This.AdoConn)
				EndIf
			EndIf
			This.AdoConn = Null
		EndIf
		Return .t.
	Endproc

	*==============================================================
	Function IsPrepared()
		* Retorna .T. si ya hay un SP preparado
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return not IsNull(This.AdoConn) or not IsNull(This.AdoCmd)
	EndFunc

	*==============================================================
	Function Execute( lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Ejecuta un SP "de accion" (solo retorna info de error, y
		* opcionalmente parámetros de output)
		* Retorna True si Ok, o bien .F. y la info en el objeto Err
		* MODO DE USO: Puede ser invocado de dos formas
		* 1) Sin lcSp (ni lvP1...); requiere que previamente se invoque 
		*    a .Preparar y se asignen los parametros en la coleccion .Parameters
		* 2) Con lcSp (y opc. lvP1...). Si se especifican parámetros,
		*    los mismos se cargan en la coleccion EN ESE ORDEN despues de hacer 
		*    el .Refresh.  
		* NOTAS: 
		* - No incluir en la lista los parámetros generales de error!!!
		* - Si se requieren más de ocho parámetros usar el .Prepare y asignarlos antes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcExecute( Pcount(),lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
	Endfunc

	*==============================================================
	Function GetRsAdo(lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Ejecuta un SP que retorna recordset
		* Retorna el Rs si Ok, o bien NULL y la info en el objeto Err
		* RESTANTES PARAMETROS: Ver metodo Execute
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		#Define CANT_PAR_SALTEAR	0  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		1  && posicion del argumento lcSp
		
		Local lnCant, ln, lnErr
		Local loRs as ADODB.Recordset
		Local loErr
		
		This.Err.Reset
		*-- prepara y carga parametros variables [IF hay argumentos]
		If Pcount() >= POSIC_ARG_SP
			If This.Prepare( lcSp) Then
				loErr = CreateObject("Err")
				
				lnCant = Min(Pcount()-POSIC_ARG_SP, ;
					This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
				For ln=1 to lnCant
					loErr.Do("lvP1.Value = lvP2", This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)), Evaluate("lvP"+Transform(ln)))
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
						Exit
					EndIf
					*This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
					*	= Evaluate("lvP"+Transform(ln))
				Next
				loErr = Null
			EndIf 
		EndIf 
		
		*-- ejecuta el comando
		If This.IsOk
			loRs = This.EjecutarRs(lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		EndIf 
		
		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			Else 				
				If loRs.State # adStateOpen
					This.Err.SetNew(-1, "No pudo obtenerse el recordset",;
						Iif(This.AdoConn.Errors.Count = 0, "" ,;
						Nvl(This.AdoConn.Errors.Item[0].Description,"")))
				EndIf 
			EndIf 
		EndIf 
		
		Return Iif(This.IsOk, loRs, NULL)
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 
	EndFunc 

	*==============================================================
	Function GetStrXml(lcStrFormat,lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Ejecuta un SP que retorna XML
		* Retorna el XML si Ok, o bien "" y la info en el objeto Err
		* Parámetro lcStrFormat (output): retorna StrFormat
		* RESTANTES PARAMETROS: Ver metodo Execute
		* - No debe incluirse en la lista el param. @StrFormat (formato XML)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		#Define CANT_PAR_SALTEAR	1  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		2  && posicion del argumento lcSp
		
		Local lnCant, ln, lcXml, lnErr
		Local loErr

		This.Err.Reset
		*-- prepara y carga parametros variables [IF hay argumentos]
		If Pcount() >= POSIC_ARG_SP
			If This.Prepare( lcSp) Then
				loErr = CreateObject("Err")
				
				lnCant = Min(Pcount()-POSIC_ARG_SP, ;
				This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
				For ln=1 to lnCant
					loErr.Do("lvP1.Value = lvP2", This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)), Evaluate("lvP"+Transform(ln)))
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
						Exit
					EndIf
					*This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
					*	= Evaluate("lvP"+Transform(ln))
				Next
				loErr = Null
			EndIf 
		EndIf 
		*-- carga parametros fijos
		If This.IsOk
			This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value = ""
		EndIf 

		*-- ejecuta el comando
		If This.IsOk
			lcXml =	This.RecallXml()
		EndIf 
		
		*-- analiza retorno XML de error
		If This.IsOk
			This.ValidarXml( lcXml, This.NombreSp)
		EndIf 
		
		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value 
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			EndIf 
		EndIf 

		*-- asigna param. de output
		If This.IsOk 
			lcStrFormat = Alltrim(This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value)
		EndIf 
		
		Return Iif(This.IsOk, lcXml, "")
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 
	EndFunc 

EndDefine 

**************************************************************************************
Define Class CCmdSql as CCmd
**************************************************************************************

	*==============================================================
	Protected Function ProcExecute( lnCantPar,lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* [DE USO INTERNO] Implementa metodos Execute
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		#Define CANT_PAR_SALTEAR	0  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		1  && posicion del argumento lcSp en invocac. original
		
		Local lnCant, ln, lnErr, lnIntentos
		Local loAdoHandler
		Local loErr

		This.Err.Reset
		loAdoHandler = This.Global.GetAdoHandler()
		
		*-- prepara y carga parametros variables [IF hay argumentos]
		If lnCantPar >= POSIC_ARG_SP
			If This.Prepare( lcSp) Then
				loErr = CreateObject("Err")

				lnCant = Min(lnCantPar-POSIC_ARG_SP, ;
					This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
				For ln = 1 to lnCant
					loErr.Do("lvP1.Value = lvP2", This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)), Evaluate("lvP"+Transform(ln)))
					If loErr.Value <> 0
						This.Err.SetFrom(loErr, loErr.Value)
						Exit
					EndIf
					*This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
					*	= Evaluate("lvP"+Transform(ln))
				Next
				loErr = Null
			Else
				Return .f.
			EndIf 
		EndIf 

		*-- Si es desarrollo, o bajo transacción, nunca reintenta la ejecución
		lnIntentos = 1 + Iif(This.Global.EsPcDesarrollo or This.Global.EsTransaccional, 0, This.Reintento)

		*-- itera una o más veces		
		DO while lnIntentos > 0
			This.Err.Reset

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			*-- realiza la invocación
			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Execute()", This.AdoCmd, , This.NombreSp)
			Else
				This.Err.Do("lvP1.CmdExecute(lvP2)", loAdoHandler, This.AdoCmd, This.NombreSp)
			EndIf

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf

			*-- si hubo error genérico, toma el nro. de la coleccion de errores
			If This.Err.Value = 1429 and This.AdoConn.Errors.Count > 0 ;
					and This.AdoConn.Errors(0).NativeError # 0
				This.Err.Value = This.AdoConn.Errors(0).NativeError
			Else
				If This.AdoConn.Errors.Count > 0 And This.AdoConn.Errors(0).NativeError # 0
					This.Err.SetNew(-1, "Microsoft SQL Native Client: " + Transform(This.AdoConn.Errors(0).NativeError) + " - " + This.AdoConn.Errors(0).Description)
				EndIf
			EndIf

			*-- En caso de dar TimeOut cambia el mensaje del cartel ...
			If (This.Err.Value = 0x80040E31) or;
					(This.Err.Value = 1429 and This.Err.OleExtCode = 3633)
				loErr = CREATEOBJECT("Err","sp: "+ ;
					STRTRAN(STRTRAN(STRTRAN(STRTRAN(This.AdoCmd.CommandText,'{',''),'}',''),'?',''),',',''))
				loErr.SetNew( -1, "La operación no pudo ser finalizada (TimeOut). [#1]")
				This.Err.SetFrom(loErr, -1)
			EndIf

			*-- abandona el loop salvo que el error sea Deadlock 
			If This.Err.Value # 1205 and not 'deadlock' $ Lower(This.Err.Msg)
				Exit
			EndIf 

			*-- reasigna el mensaje de error e itera
			This.Err.Msg = "Su transacción no pudo ser completada (Deadlock). [#1]"
			lnIntentos = lnIntentos -1
		EndDo

		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value 
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			EndIf 
		EndIf 
		loAdoHandler = null
		
		Return This.IsOk
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 
	Endfunc

	*==============================================================
	Function ExecuteRet( lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Identica a Execute, pero no retorna .T./.F. sino:
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not This.ProcExecute( Pcount(),lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
				lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
			Return Null
		EndIf 
		If Lower(This.AdoCmd.Parameters(This.AdoCmd.Parameters.Count-1).Name) == "@cvalorretorno"
			Return This.AdoCmd.Parameters(This.AdoCmd.Parameters.Count-1).Value
		EndIf
		Return ''
	EndFunc 

	*==============================================================
	Function ExecuteWithRs( lcSp,loRs,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Equivalente a Execute (retorna .T. / .F.)
		* pero recibe como primer parametro un RS ADO que convierte 
		* a XML para pasarlo (en el mismo lugar) al stored procedure.
		* IMPORTANTE: en la implementación Oracle, podría internamente
		* recorrer el recordset invocando N veces a un stored proc. convencional
		* con parámetros "escalares" (no un set de datos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		Local loStm as ADODB.Stream
		Local loSB

		loStm = CreateObject("ADODB.Stream")
		loStm.Open()
		loRs.Save( loStm, adPersistXML)
		With loStm
			.Position = 0
			*-- Para Xml con mas de 512 Kb es mejor hacer la concatenación con el StringBuilder
	    	If .Size > 524288 	&& 512 Kb
				loSB = CreateObject("cStringBuilder", 1048576)	&& 1 Mb
				loSB.Append('<?xml version="1.0" encoding="windows-1252" ?>')
	    		Do While Not .Eos
	    			loSB.Append(.ReadText(131072))	&& 128 Kb
			    EndDo
			    lcXml = loSB.GetString()
			    loSB = Null
	    	Else
				lcXml = '<?xml version="1.0" encoding="windows-1252" ?>'
	    		Do While Not .Eos
					lcXml = lcXml + .ReadText(131072)
				EndDo
			EndIf
			.Close
		EndWith
		loStm = Null
		
		Return This.ProcExecute( Pcount(),lcSp,lcXml,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
	Endfunc

	*==============================================================
	Function ExecuteWithCursor( lcSp,lcAlias,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Equivalente a Execute (retorna .T. / .F.)
		* pero recibe como primer parametro el alias de un cursor Fox que convierte 
		* a XML para pasarlo (en el mismo lugar) al stored procedure.
		* IMPORTANTE: en la implementación Oracle, podría internamente
		* recorrer el recordset invocando N veces a un stored proc. convencional
		* con parámetros "escalares" (no un set de datos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		lcXml = ''
		CursorToXML( lcAlias, "lcXml", 3)
		Return This.ProcExecute( Pcount(),lcSp,lcXml,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
	Endfunc

	*==============================================================
	Proc Prepare( lcSp)
		* Abre la conexion, instancia el ADO Command, asigna el nombre del sp
		* (sin prefijo ni "_", porque se lo agrega internamente)
		* e invoca a Refresh para poblar la coleccion de parametros
		* (puede accederse a la misma como .AdoCmd.Parameters)
		* Debe validarse si hubo error! (retorno .F., info en el objeto .Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		This.Err.Reset
		If This.IsPrepared()
			This.Err.SetNew(,"No puede preparar otro Cmd sin invocar a Reset")
		EndIf 
		*-- instancia y abre la conexión
		If This.IsOk
			This.AdoConn = CreateObject("ADODB.Connection")
			This.AdoConn.ConnectionString = This.DBInfo.GetOledbConnStr()
			This.AdoConn.CursorLocation = adUseClient
			* Al objeto Connection de ADO se le asigna el ConnectionTimeout y CommandTimeout con un valor por default. 
			* Igualmente el TimeOut lo maneja directamente el objeto Command. Esto porque se detecto que si no se definen 
			* estas propiedades en el objeto Connection, cuando hay mucha carga, ADO no responde en forma correcta
			This.AdoConn.ConnectionTimeout = 15
			This.AdoConn.CommandTimeout = 30
			This.Err.Do("lvP1.Open", This.AdoConn, , lcSp)
		EndIf
		
*GL*			*-- si corresponde asigna el "TX ISOLATION LEVEL"
*GL*			If This.IsOk and not Empty(This.IsolationLevel)
*GL*				This.Err.Do("lvP1.Execute('SET TRANSACTION ISOLATION LEVEL ";
*GL*					+This.IsolationLevel+"')", This.AdoConn, , lcSp)
*GL*			EndIf
		
		*-- instancia y asigna el Command, realiza el Refresh
		If This.IsOk
			This.NombreSp = This.PrefijoSp + lcSp
			This.AdoCmd = CreateObject("ADODB.Command")
			With This.AdoCmd
				.ActiveConnection = This.AdoConn
				.CommandText = This.NombreSp
				.CommandType = adCmdStoredProc

				*-- valida / modifica Timeout
				DO case
				Case This.TimeoutCmd < 0  	&& indefinido
					.CommandTimeout = 0
				Case This.TimeoutCmd = 0  	&& default
					.CommandTimeout = 150
				Case This.TimeoutCmd > 300	&& error!
					This.Err.SetNew( , "El Timeout del objeto Command no puede superar 300 segundos", "")
				Otherwise					&& valor especificado
					.CommandTimeout = This.TimeoutCmd
				EndCase 
				
				* .Parameters.Refresh
				If This.IsOk
					If This.Err.Do("lvP1.Refresh", .Parameters, , This.NombreSp);
							And .Parameters.Count = 0 Then
						This.Err.SetNew( , "Stored procedure inexistente o sin parámetros", This.NombreSp)
					EndIf
				EndIf
			EndWith
		EndIf 
		
		*-- carga parametros fijos
		If This.IsOk
			This.AdoCmd.Parameters.Item(1).Value = 0x5000
			This.AdoCmd.Parameters.Item(2).Value = ""
			This.AdoCmd.Parameters.Item(3).Value = This.Global.Usuario
			This.AdoCmd.Parameters.Item(4).Value = This.Global.Terminal
		EndIf 
		Return This.IsOk
	Endproc

	*==============================================================
	Function RecallXml()
		*-- ejecuta el comando XML para SQL Server
		*-- Retorna el XML
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loStream,lcXml,lnIntentos
		Local loAdoHandler
		Local loErr
		Local loSB

	    loStream = CreateObject("ADODB.Stream")
	    loStream.Open
	    This.AdoCmd.Properties("Output Stream") = loStream
		loAdoHandler = This.Global.GetAdoHandler()

		*-- Si es desarrollo, o bajo transacción, nunca reintenta la ejecución
		lnIntentos = 1 + Iif(This.Global.EsPcDesarrollo or This.Global.EsTransaccional, 0, This.Reintento)

		*-- itera una o más veces		
		DO while lnIntentos > 0
			This.Err.Reset

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			*-- realiza la invocación
			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Execute(,,"+Transform(adExecuteStream)+")", This.AdoCmd, , This.NombreSp)
			Else
				This.Err.Do("lvP1.CmdExecute(lvP2,"+Transform(adExecuteStream)+")", loAdoHandler, This.AdoCmd, This.NombreSp)
			EndIf

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf

			*-- si hubo error genérico, toma el nro. de la coleccion de errores
			If This.Err.Value = 1429 and This.AdoConn.Errors.Count > 0 ;
					and This.AdoConn.Errors(0).NativeError # 0
				This.Err.Value = This.AdoConn.Errors(0).NativeError
			Else
				If This.AdoConn.Errors.Count > 0 And This.AdoConn.Errors(0).NativeError # 0
					This.Err.SetNew(-1, "Microsoft SQL Native Client: " + Transform(This.AdoConn.Errors(0).NativeError) + " - " + This.AdoConn.Errors(0).Description)
				EndIf
			EndIf

			*-- En caso de dar TimeOut cambia el mensaje del cartel ...
			If (This.Err.Value = 0x80040E31) or;
					(This.Err.Value = 1429 and This.Err.OleExtCode = 3633)
				loErr = CREATEOBJECT("Err","sp: "+ ;
					STRTRAN(STRTRAN(STRTRAN(STRTRAN(This.AdoCmd.CommandText,'{',''),'}',''),'?',''),',',''))
				loErr.SetNew( -1, "La operación no pudo ser finalizada (TimeOut). [#1]")
				This.Err.SetFrom(loErr, -1)
			EndIf

			*-- abandona el loop salvo que el error sea Deadlock 
			If This.Err.Value # 1205 and not 'deadlock' $ Lower(This.Err.Msg)
				Exit
			EndIf 

			*-- reasigna el mensaje de error e itera
			This.Err.Msg = "Su transacción no pudo ser completada (Deadlock). [#1]"
			lnIntentos = lnIntentos -1
		EndDo

		If This.IsOk
		    *-------------------------------------------------------------------
		    *-- Era un ReadText(-1), pero en ADO 2.6 anda muy lento
		    *-- Microsoft aconseja hacer esto (Q280067):
		    *-------------------------------------------------------------------
		    lcXml = Space(0)
		    With loStream
				.Position = 0
				*-- Para Xml con mas de 512 Kb es mejor hacer la concatenación con el StringBuilder
		    	If .Size > 524288 	&& 512 Kb
					loSB = CreateObject("cStringBuilder", 1048576)	&& 1 Mb
		    		Do While Not .Eos
		    			loSB.Append(.ReadText(131072))	&& 128 Kb
				    EndDo
				    lcXml = loSB.GetString()
				    loSB = Null
		    	Else
		    		Do While Not .Eos
		    			lcXml = lcXml + .ReadText(131072)
				    EndDo
				EndIf
			EndWith
		EndIf 
	    loStream.Close
	    loStream = Null
		loAdoHandler = null

	    Return lcXml
	EndFunc

	*==============================================================
	Function ValidarXml(lcXml, lcCmdText)
		* Verifica si hay indicacion de error del Provider 
		* en el XML recibido de un SP
		* En caso de error asigna info y retorna .F.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, ln2, lc, lnValue, lcMsg, lcSource
		If Left(lcXml,12)="<?MSSQLError"
			lnValue = -1
			ln = At('HResult="', lcXml)
			If ln>0 
				lc = Substr(lcXml, ln+9)
				ln = At('"',lc)
				If ln>0
					lnValue = Evaluate(Left(lc,ln-1))
				Endif
			EndIf 

			lcSource = ''
			ln = At('Source="', lcXml)
			If ln>0 
				lc = Substr(lcXml, ln+8)
				ln = At('"',lc)
				If ln>0
					lcSource = Left(lc,ln-1)
				Endif
			EndIf 

			lcMsg = 'Error al obtener XML'
			ln = At('Description="', lcXml)
			If ln>0 
				lc = Substr(lcXml, ln+13)
				ln = At('"',lc)
				If ln>1
					lcMsg = lcMsg+":"+Chr(13)+Left(lc,ln-1)
				Endif
			EndIf 
			
			This.Err.SetNew( lnValue, lcMsg, lcSource, lcCmdText)			
			Return .F.
		EndIf 
		Return .T.
	EndFunc 

	*==============================================================
	Function EjecutarRs(lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		*-- ejecuta el comando del RecordSet SQL Server
		*-- Retorna el Rs
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs as ADODB.Recordset
		local lnIntentos
		Local loAdoHandler
		Local loErr
		Private poAdoCmd

		*-- preparación
		loRs = CreateObject("ADODB.Recordset")
		With loRs
			.CursorType = adOpenForwardOnly		&& adOpenStatic
			.LockType = This.RsLockType
			.CursorLocation = adUseClient
			.CacheSize = This.RsCacheSize
		EndWith

		loAdoHandler = This.Global.GetAdoHandler()

		*-- Si es desarrollo, o bajo transacción, nunca reintenta la ejecución
		lnIntentos = 1 + Iif(This.Global.EsPcDesarrollo or This.Global.EsTransaccional, 0, This.Reintento)

		*-- itera una o más veces		
		DO while lnIntentos > 0
			This.Err.Reset
			poAdoCmd = This.AdoCmd

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			*-- realiza la invocación
			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Open(poAdoCmd)", loRs, , This.NombreSp)
			Else
				This.Err.Do("lvP1.RsOpen(lvP2,poAdoCmd)", loAdoHandler, loRs, This.NombreSp)
			EndIf 

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf

			poAdoCmd = Null
			
			*-- si hubo error genérico, toma el nro. de la coleccion de errores
			If This.Err.Value = 1429 and This.AdoConn.Errors.Count > 0 ;
					and This.AdoConn.Errors(0).NativeError # 0
				This.Err.Value = This.AdoConn.Errors(0).NativeError
			Else
				If This.AdoConn.Errors.Count > 0 And This.AdoConn.Errors(0).NativeError # 0
					This.Err.SetNew(-1, "Microsoft SQL Native Client: " + Transform(This.AdoConn.Errors(0).NativeError) + " - " + This.AdoConn.Errors(0).Description)
				EndIf
			EndIf
			
			*-- En caso de dar TimeOut cambia el mensaje del cartel ...
			If (This.Err.Value = 0x80040E31) or;
					(This.Err.Value = 1429 and This.Err.OleExtCode = 3633)
				loErr = CREATEOBJECT("Err","sp: "+ ;
					STRTRAN(STRTRAN(STRTRAN(STRTRAN(This.AdoCmd.CommandText,'{',''),'}',''),'?',''),',',''))
				loErr.SetNew( -1, "La operación no pudo ser finalizada (TimeOut). [#1]")
				This.Err.SetFrom(loErr, -1)
			EndIf

			*-- abandona el loop salvo que el error sea Deadlock 
			If This.Err.Value # 1205 and not 'deadlock' $ Lower(This.Err.Msg)
				Exit
			EndIf 

			*-- reasigna el mensaje de error e itera
			This.Err.Msg = "Su transacción no pudo ser completada (Deadlock). [#1]"
			lnIntentos = lnIntentos -1
		EndDo
		loAdoHandler = null
		
		Return Iif(This.IsOk, loRs, NULL)
	EndFunc
	*========================================================================
	Function SaveStrXML(lcStrFormat,lcOutFileFullPath,lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Ejecuta un SP que retorna XML
		* esta implementación deja el XML retornado por el sp en disco.
		* el segundo parametro es el fullpath del archivo a generar.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		#Define CANT_PAR_SALTEAR	1  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		2  && posicion del argumento lcSp
		
		Local lnCant, ln, lcXml, loStream, lnErr
		Local lnReintento, loAdoHandler, lnFileHandler
		Local lcXMLHeader, lcSchemaFullPath
		Local loErr

		This.Err.Reset
		
		*-- verifica el path del schema
		If Empty(lcOutFileFullPath)
			This.Err.SetNew(,'Path o nombre de archivo incorrecto')
		EndIf 
			
		*-- prepara y carga parametros variables [IF hay argumentos]
		If This.IsOk

			If Pcount() >= POSIC_ARG_SP
				If This.Prepare( lcSp) Then
					loErr = CreateObject("Err")
					
					lnCant = Min(Pcount()-POSIC_ARG_SP, ;
					This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
					For ln=1 to lnCant
						loErr.Do("lvP1.Value = lvP2", This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)), Evaluate("lvP"+Transform(ln)))
						If loErr.Value <> 0
							This.Err.SetFrom(loErr, loErr.Value)
							Exit
						EndIf
						*This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
						*	= Evaluate("lvP"+Transform(ln))
					Next
					loErr = Null
				EndIf 
			EndIf 
		
		EndIf 

		*-- carga parametros fijos
		If This.IsOk
			This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value = ""
		EndIf 

		*-- ejecuta el comando
		If This.IsOk
		    loStream = CreateObject("ADODB.Stream")
		    loStream.Open
		    This.AdoCmd.Properties("Output Stream") = loStream

			loAdoHandler = This.Global.GetAdoHandler()

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Execute(,,"+Transform(adExecuteStream)+")", This.AdoCmd, , This.NombreSp)
			Else
				This.Err.Do("lvP1.CmdExecute(lvP2,"+Transform(adExecuteStream)+")", loAdoHandler, This.AdoCmd, This.NombreSp)
			EndIf

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf
			
			If This.IsOk
				*-- genera schema
				lcSchemaFullPath = Addbs(JustPath(lcOutFileFullPath)) + 'esquema.xsd'
				If not File(lcSchemaFullPath)
					this.err.setnew(,'falta el archivo de schema')
				EndIf 
				
				*-- crea el archivo
				If this.isok
					
					lnFileHandler = Fcreate(lcOutFileFullPath)
					If lnFileHandler < 0
						This.Err.SetNew(,'No pudo crearse el archivo')
					EndIf 

					lcXMLHeader = '<?xml version = "1.0" encoding="Windows-1252" standalone="yes"?>' + Chr(13) + ;
								  '<VFPData xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' + Chr(13) + ;
		  						  'xsi:noNamespaceSchemaLocation="' + lcSchemaFullPath  + '">' + Chr(13)

					If 0 = Fwrite(lnFileHandler,lcXMLHeader)
						This.Err.SetNew(,,'Error escribiendo el archivo')
						Fclose(lnFileHandler)
					EndIf 
			
				    *-------------------------------------------------------------------
				    *-- Era un ReadText(-1), pero en ADO 2.6 anda muy lento
				    *-- Microsoft aconseja hacer esto (Q280067):
				    *-------------------------------------------------------------------
				    With loStream
				    	Do while Not .Eos
				    		If 0 = Fwrite(lnFileHandler,.ReadText(131072))
				    			This.err.setnew(,'Error escribiendo el archivo')
				    			Fclose(lnFileHandler)
				    			Exit
				    		EndIf 
					    EndDo
					    
					    If 0 = Fwrite(lnFileHandler,'</VFPData>')
					    	This.err.setnew(,'Error escribiendo el archivo')
					   	EndIf
					   	
		    			Fclose(lnFileHandler)
					Endwith
				    *-------------------------------------------------------------------
				    
				EndIf 	    
			Else

				*-- Vuelve a reintentar la ejecución del comando si corresponde
				*-- solo si el servidor de datos devuelve error de deadlock

				*-- Si es desarrollo no reintenta la ejecución
				lnReintento = Iif(This.Global.EsPcDesarrollo or This.Global.EsTransaccional, 0, This.Reintento)

				Do While !This.IsOk And This.AdoConn.Errors.Count > 0;
						 and (This.AdoConn.Errors(0).NativeError == 1205 or 'deadlock' $ Lower(This.AdoConn.Errors(0).Description));
						 and lnReintento # 0
					This.Err.Reset

					*-- verifica si corresponde logging de invocaciones a SP
					If Not Empty(This.Global.LogSQLFile)
						This.Global.LogSQLTime = Datetime()
					EndIf

					If IsNull(loAdoHandler) && invocacion directa, sincrónica
						This.Err.Do("lvP1.Execute(,,"+Transform(adExecuteStream)+")", This.AdoCmd, , This.NombreSp)
					Else
						This.Err.Do("lvP1.CmdExecute(lvP2,"+Transform(adExecuteStream)+")", loAdoHandler, This.AdoCmd, This.NombreSp)
					EndIf

					*-- verifica si corresponde logging de invocaciones a SP
					If Not Empty(This.Global.LogSQLFile)
						StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
								+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
								+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
					EndIf

					If This.IsOk
						If 0 = Fwrite(lnFileHandler, loStream.ReadText(-1))
			    			This.err.setnew(,'Error escribiendo el archivo')
			    			Fclose(lnFileHandler)
			    			Exit
			    		EndIf 
					EndIf
					lnReintento = lnReintento - 1
				EndDo

				*-- abandona el loop salvo que el error sea Deadlock 
				If This.Err.Value == 1205 Or 'deadlock' $ Lower(This.Err.Msg)
					*-- reasigna el mensaje de error
					This.Err.Msg = "Su transacción no pudo ser completada (Deadlock). [#1]"
				EndIf 
								
				*-- En caso de dar TimeOut cambia el mensaje del cartel ...
				If (This.Err.Value = 0x80040E31) or;
						(This.Err.Value = 1429 and This.Err.OleExtCode = 3633)
				loErr = CREATEOBJECT("Err","sp: "+ ;
					STRTRAN(STRTRAN(STRTRAN(STRTRAN(This.AdoCmd.CommandText,'{',''),'}',''),'?',''),',',''))
					loErr.SetNew( -1, "La operación no pudo ser finalizada (TimeOut). [#1]")
					This.Err.SetFrom(loErr, -1)
				EndIf
				
				Fclose(lnFileHandler)

			EndIf

		    loStream.Close
		    loStream = Null

		EndIf 
		
		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value 
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			EndIf 
		EndIf 

		*-- asigna param. de output
		If This.IsOk 
			lcStrFormat = Alltrim(This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value)
		EndIf 
		loAdoHandler = null
		
		Return Iif(This.IsOk, "", null)
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 
	EndFunc 
	*========================================================================
	Function SaveStrXmlMult(lcStrFormat,lcOutFileFullPath,lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Ejecuta un SP que retorna XML
		* esta implementación deja el XML retornado por el sp en disco.
		* similar a SaveStrXml pero no adiciona el schema al documento xml.
		* el segundo parametro es el fullpath del archivo a generar.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		#Define CANT_PAR_SALTEAR	1  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		2  && posicion del argumento lcSp
		
		Local lnCant, ln, lcXml, loStream, lnErr
		Local lnReintento, loAdoHandler, lnFileHandler
		Local loErr

		This.Err.Reset
		
		*-- verifica el path del schema
		If Empty(lcOutFileFullPath)
			This.Err.SetNew(,'Path o nombre de archivo incorrecto')
		EndIf 
			
		*-- prepara y carga parametros variables [IF hay argumentos]
		If This.IsOk

			If Pcount() >= POSIC_ARG_SP
				If This.Prepare( lcSp) Then
					loErr = CreateObject("Err")
					
					lnCant = Min(Pcount()-POSIC_ARG_SP, ;
					This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
					For ln=1 to lnCant
						loErr.Do("lvP1.Value = lvP2", This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)), Evaluate("lvP"+Transform(ln)))
						If loErr.Value <> 0
							This.Err.SetFrom(loErr, loErr.Value)
							Exit
						EndIf
						*This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
						*	= Evaluate("lvP"+Transform(ln))
					Next
					loErr = Null
				EndIf 
			EndIf 
		
		EndIf 

		*-- carga parametros fijos
		If This.IsOk
			This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value = ""
		EndIf 

		*-- ejecuta el comando
		If This.IsOk

		    loStream = CreateObject("ADODB.Stream")
		    loStream.Open
		    This.AdoCmd.Properties("Output Stream") = loStream

			loAdoHandler = This.Global.GetAdoHandler()

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Execute(,,"+Transform(adExecuteStream)+")", This.AdoCmd, , This.NombreSp)
			Else
				This.Err.Do("lvP1.CmdExecute(lvP2,"+Transform(adExecuteStream)+")", loAdoHandler, This.AdoCmd, This.NombreSp)
			EndIf

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf

			If This.IsOk
				*-- crea el archivo
				If this.isok
					
					lnFileHandler = Fcreate(lcOutFileFullPath)
					If lnFileHandler < 0
						This.Err.SetNew(,'No pudo crearse el archivo')
					EndIf 


					If 0 = Fwrite(lnFileHandler,'<Tables>')
						This.Err.SetNew(,,'Error escribiendo el archivo')
						Fclose(lnFileHandler)
					EndIf 
			
				    *-------------------------------------------------------------------
				    *-- Era un ReadText(-1), pero en ADO 2.6 anda muy lento
				    *-- Microsoft aconseja hacer esto (Q280067):
				    *-------------------------------------------------------------------
				    With loStream
				    	Do while Not .Eos
				    		If 0 = Fwrite(lnFileHandler,.ReadText(131072))
				    			This.err.setnew(,'Error escribiendo el archivo')
				    			Fclose(lnFileHandler)
				    			Exit
				    		EndIf 
					    EndDo
					    
					    If 0 = Fwrite(lnFileHandler,'</Tables>')
					    	This.err.setnew(,'Error escribiendo el archivo')
					   	EndIf
					   	
		    			Fclose(lnFileHandler)
					Endwith
				    *-------------------------------------------------------------------
				    
				EndIf 	    
			Else

				*-- Vuelve a reintentar la ejecución del comando si corresponde
				*-- solo si el servidor de datos devuelve error de deadlock

				*-- Si es desarrollo no reintenta la ejecución
				lnReintento = Iif(This.Global.EsPcDesarrollo or This.Global.EsTransaccional, 0, This.Reintento)

				Do While !This.IsOk And This.AdoConn.Errors.Count > 0;
						 and (This.AdoConn.Errors(0).NativeError == 1205 or 'deadlock' $ Lower(This.AdoConn.Errors(0).Description));
						 and lnReintento # 0
					This.Err.Reset

					*-- verifica si corresponde logging de invocaciones a SP
					If Not Empty(This.Global.LogSQLFile)
						This.Global.LogSQLTime = Datetime()
					EndIf

					If IsNull(loAdoHandler) && invocacion directa, sincrónica
						This.Err.Do("lvP1.Execute(,,"+Transform(adExecuteStream)+")", This.AdoCmd, , This.NombreSp)
					Else
						This.Err.Do("lvP1.CmdExecute(lvP2,"+Transform(adExecuteStream)+")", loAdoHandler, This.AdoCmd, This.NombreSp)
					EndIf

					*-- verifica si corresponde logging de invocaciones a SP
					If Not Empty(This.Global.LogSQLFile)
						StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
								+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
								+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
					EndIf

					If This.IsOk
						If 0 = Fwrite(lnFileHandler, loStream.ReadText(-1))
			    			This.err.setnew(,'Error escribiendo el archivo')
			    			Fclose(lnFileHandler)
			    			Exit
			    		EndIf 
					EndIf
					lnReintento = lnReintento - 1
				EndDo

				*-- abandona el loop salvo que el error sea Deadlock 
				If This.Err.Value == 1205 Or 'deadlock' $ Lower(This.Err.Msg)
					*-- reasigna el mensaje de error
					This.Err.Msg = "Su transacción no pudo ser completada (Deadlock). [#1]"
				EndIf 
								
				*-- En caso de dar TimeOut cambia el mensaje del cartel ...
				If (This.Err.Value = 0x80040E31) or;
						(This.Err.Value = 1429 and This.Err.OleExtCode = 3633)
				loErr = CREATEOBJECT("Err","sp: "+ ;
					STRTRAN(STRTRAN(STRTRAN(STRTRAN(This.AdoCmd.CommandText,'{',''),'}',''),'?',''),',',''))
					loErr.SetNew( -1, "La operación no pudo ser finalizada (TimeOut). [#1]")
					This.Err.SetFrom(loErr, -1)
				EndIf
				
				Fclose(lnFileHandler)

			EndIf

		    loStream.Close
		    loStream = Null

		EndIf 
		
		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value 
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			EndIf 
		EndIf 

		*-- asigna param. de output
		If This.IsOk 
			lcStrFormat = Alltrim(This.AdoCmd.Parameters.Item(beCantParSpUniv+1).Value)
		EndIf 
		loAdoHandler = null
		
		Return Iif(This.IsOk, "", null)
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 

		
	EndFunc 
	*========================================================================
	

EndDefine
**************************************************************************************

**************************************************************************************
Define Class CCmdOra as CCmd
**************************************************************************************
	
	*==============================================================
	Protected Function ProcExecute( lnCantPar,lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* [DE USO INTERNO] Implementa metodos Execute
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		#Define CANT_PAR_SALTEAR	0  && parámetros inic.propios en este tipo de SP
		#Define POSIC_ARG_SP  		1  && posicion del argumento lcSp en invocac. original
		
		Local lnCant, ln, lnErr
		Local loAdoHandler
		
		This.Err.Reset
		*-- prepara y carga parametros variables [IF hay argumentos]
		If lnCantPar >= POSIC_ARG_SP
			If This.Prepare( lcSp) Then
				lnCant = Min(lnCantPar-POSIC_ARG_SP, ;
					This.AdoCmd.Parameters.Count -1 - (beCantParSpUniv+CANT_PAR_SALTEAR))
				For ln = 1 to lnCant
					This.AdoCmd.Parameters.Item( ln +(beCantParSpUniv+CANT_PAR_SALTEAR)).Value ;
						= Evaluate("lvP"+Transform(ln))
				Next
			EndIf 
		EndIf 

		*-- ejecuta el comando
		If This.IsOk
			loAdoHandler = This.Global.GetAdoHandler()

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				This.Global.LogSQLTime = Datetime()
			EndIf

			If IsNull(loAdoHandler) && invocacion directa, sincrónica
				This.Err.Do("lvP1.Execute()", This.AdoCmd, , This.NombreSp)
			Else
				This.Err.Do("lvP1.CmdExecute(lvP2)", loAdoHandler, This.AdoCmd, This.NombreSp)
			EndIf

			*-- verifica si corresponde logging de invocaciones a SP
			If Not Empty(This.Global.LogSQLFile)
				StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
						+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
						+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
			EndIf
		EndIf 

		*-- analiza parametros de error
		If This.IsOk
			lnErr = This.AdoCmd.Parameters.Item(1).Value 
			If lnErr # 0
				If lnErr = 0x5000 then
					This.Err.SetNew( , "El stored procedure no retornó informacion de resultado", This.NombreSp)
				Else
					This.Err.SetNew( lnErr, ;
						This.AdoCmd.Parameters.Item(2).Value, , ;
						This.NombreSp)
				EndIf 
			EndIf 
		EndIf 
		
		Return This.IsOk
		#UnDefine CANT_PAR_SALTEAR
		#UnDefine POSIC_ARG_SP 
	Endfunc

	*==============================================================
	Function ExecuteRet( lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
			lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Identica a Execute, pero no retorna .T./.F. sino:
		* - Si Ok retorna '' (o el valor del parametro @cValorRetorno)
		* - Si error retorna Null, y asigna props. error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not This.ProcExecute( Pcount(),lcSp,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10, ;
				lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
			Return Null
		EndIf 

		If Lower(This.AdoCmd.Parameters(This.AdoCmd.Parameters.Count-1).Name) == "cvalorretorno"
			Return This.AdoCmd.Parameters(This.AdoCmd.Parameters.Count-1).Value
		EndIf
		Return ''
	EndFunc 

	*==============================================================
	Function ExecuteWithRs( lcSp,loRs,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Equivalente a Execute (retorna .T. / .F.)
		* pero recibe como primer parametro un RS ADO que convierte 
		* a XML para pasarlo (en el mismo lugar) al stored procedure.
		* IMPORTANTE: en la implementación Oracle, podría internamente
		* recorrer el recordset invocando N veces a un stored proc. convencional
		* con parámetros "escalares" (no un set de datos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Err.SetNew( , "Método "+Program()+" no implementado aún para Oracle")
		Return .f.
	Endfunc

	*==============================================================
	Function ExecuteWithCursor( lcSp,lcAlias,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		* Equivalente a Execute (retorna .T. / .F.)
		* pero recibe como primer parametro el alias de un cursor Fox que convierte 
		* a XML para pasarlo (en el mismo lugar) al stored procedure.
		* IMPORTANTE: en la implementación Oracle, podría internamente
		* recorrer el recordset invocando N veces a un stored proc. convencional
		* con parámetros "escalares" (no un set de datos)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Err.SetNew( , "Método "+Program()+" no implementado aún para Oracle")
		Return .f.
	Endfunc

	*==============================================================
	Proc Prepare( lcSp)
		* Abre la conexion, instancia el ADO Command, asigna el nombre del sp
		* (sin prefijo ni "_", porque se lo agrega internamente)
		* e invoca a Refresh para poblar la coleccion de parametros
		* (puede accederse a la misma como .AdoCmd.Parameters)
		* Debe validarse si hubo error! (retorno .F., info en el objeto .Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local rsParam, parSP, lcCallSP
		
		This.Err.Reset
		If This.IsPrepared()
			This.Err.SetNew(,"No puede preparar otro Cmd sin invocar a Reset")
		EndIf 
		*-- instancia y abre la conexión
		If This.IsOk
			This.AdoConn = CreateObject("ADODB.Connection")
			This.AdoConn.ConnectionString = This.DBInfo.GetOledbConnStr()
			This.AdoConn.CursorLocation = adUseClient
			* Al objeto Connection de ADO se le asigna el ConnectionTimeout y CommandTimeout con un valor por default. 
			* Igualmente el TimeOut lo maneja directamente el objeto Command. Esto porque se detecto que si no se definen 
			* estas propiedades en el objeto Connection, cuando hay mucha carga, ADO no responde en forma correcta
			This.AdoConn.ConnectionTimeout = 15
			This.AdoConn.CommandTimeout = 30
			This.Err.Do("lvP1.Open", This.AdoConn, , lcSp)
		EndIf


		*-- instancia y asigna el Command, realiza el Refresh
		If This.IsOk
			This.NombreSp = This.PrefijoSp + lcSp
			lcCallSP = This.PrepararStringSP()
			
			If This.IsOk
				This.AdoCmd = CreateObject("ADODB.Command")
				rsParam = CreateObject("ADODB.Recordset")
				parSP = CreateObject("ADODB.Parameter")
				With This.AdoCmd
					.ActiveConnection = This.AdoConn
					*.CommandType = adCmdStoredProc
					.CommandText = lcCallSP

					*-- valida / modifica Timeout
					DO case
					Case This.TimeoutCmd < 0  	&& indefinido
						.CommandTimeout = 0
					Case This.TimeoutCmd = 0  	&& default
						.CommandTimeout = 150
					Case This.TimeoutCmd > 300	&& error!
						This.Err.SetNew( , "El Timeout del objeto Command no puede superar 300 segundos", "")
					Otherwise					&& valor especificado
						.CommandTimeout = This.TimeoutCmd
					EndCase 

					*-- Agrego los Parametros del Oracle
					rsParam = This.PrepararParameters(.CommandText)
					If This.IsOk
						Do While Not rsParam.EOF()
							parSP = This.AdoCmd.CreateParameter ( rsParam.Fields.Item("nombre").Value, rsParam.Fields.Item("tipo").Value, rsParam.Fields.Item("direccion").Value, IIf(Not IsNull(rsParam.Fields.Item("longitud").Value), rsParam.Fields.Item("longitud").Value, 10) )
							This.AdoCmd.Parameters.Append ( parSP )
						    rsParam.MoveNext
						EndDo
					EndIf
				EndWith
				rsParam = Null
				parSP = Null
			EndIf
		EndIf 

		*-- carga parametros fijos
		If This.IsOk
			This.AdoCmd.Parameters.Item(1).Value = 0x5000
			This.AdoCmd.Parameters.Item(2).Value = ""
			This.AdoCmd.Parameters.Item(3).Value = This.Global.Usuario
			This.AdoCmd.Parameters.Item(4).Value = This.Global.Terminal
		EndIf 

		Return This.IsOk
	EndProc
	
	
	*==============================================================
	Function RecallXml()
		*-- ejecuta el comando XML para ORACLE
		*-- Retorna el XML
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXml
		Local loAdoHandler

		This.AdoCmd.Properties("SPPrmsLOB") = .T.

		*-- Ejecuta el Store Procedure
		loAdoHandler = This.Global.GetAdoHandler()

		*-- verifica si corresponde logging de invocaciones a SP
		If Not Empty(This.Global.LogSQLFile)
			This.Global.LogSQLTime = Datetime()
		EndIf

		If IsNull(loAdoHandler) && invocacion directa, sincrónica
			This.Err.Do("lvP1.Execute()", This.AdoCmd, , This.NombreSp)
		Else
			This.Err.Do("lvP1.CmdExecute(lvP2)", loAdoHandler, This.AdoCmd, This.NombreSp)
		EndIf

		*-- verifica si corresponde logging de invocaciones a SP
		If Not Empty(This.Global.LogSQLFile)
			StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
					+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
					+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
		EndIf

		If This.IsOk
			*-- Guarda el XML que retorno el Store Procedure a una variable		
			lcXml = This.AdoCmd.Parameters(This.AdoCmd.Parameters.Count-1).Value
		EndIf

		If This.IsOk
			If Not Empty(lcXml) And Not IsNull(lcXml)
				If Left(lcXml,2) = '<?'
					lcXml = Substr(lcXml,25)
				EndIf
			EndIf
		EndIf

		
		This.AdoCmd.Properties("SPPrmsLOB") = .F.
		
		*-- Devuelve el XML
   		Return Iif(This.IsOk, lcXml, "")
	EndFunc

	*==============================================================
	Function ValidarXml(lcXml, lcCmdText)
		* Verifica si hay indicacion de error del Provider 
		* en el XML recibido de un SP
		* En caso de error asigna info y retorna .F.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Local ln, lc, lcMsg, lnValue

		If Left(lcXml,19) = "<RESULTADO DE ERROR"
			lnValue = -1
			lcMsg = 'Error al obtener XML'
			ln = At('ORA-', lcXml)
			If ln>0 
				lc = Substr(lcXml, ln+11)
				ln = At('</RES',lc)
				If ln>1
					lcMsg = lcMsg+":"+Chr(13)+Left(lc,ln-1)
				Endif
			EndIf 
			
			This.Err.SetNew( lnValue, lcMsg, , lcCmdText)			
			Return .F.
		EndIf 
		Return .T.
	EndFunc 
	
	*==============================================================
	Function PrepararStringSP()
		* Prepara el String para la llamada del Store Procedure de Oracle
		* Devuelve un String
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		#DEFINE ORACLE_SP_STRING_CALL  "{CALL Parametros.String_Llamada(?, ?, ?)}"

		Local strStringCALL As String

		*--Objetos Parámetros
		Local rsParam &&Es un ADODB.Recordset
		Local cmdParam &&Es un ADODB.Command

		*--Objetos SP
		Local parSP &&As ADODB.Parameter

		rsParam = CreateObject("ADODB.Recordset")
		cmdParam = CreateObject("ADODB.Command")
		parSP = CreateObject("ADODB.Parameter")

		*--String de CALL para strPackageSP.strNameSP
		cmdParam.ActiveConnection = This.AdoConn

		*--Parametro Package (de entrada)
		parSP = cmdParam.CreateParameter ( "p_package", adVarChar, adParamInput, 30 )
		cmdParam.Parameters.Append(parSP)
		parSP = Null

		*--Parametro Procedure (de entrada)
		parSP = cmdParam.CreateParameter ( "p_name", adVarChar, adParamInput, 30 )
		cmdParam.Parameters.Append(parSP)
		parSP = Null

		*-- Parámetro de salida
		parSP = cmdParam.CreateParameter ( "p_llamada", adVarChar, adParamOutput, 2000 )
		cmdParam.Parameters.Append(parSP)
		parSP = Null

		cmdParam.CommandText = ORACLE_SP_STRING_CALL


*Nico*	 Esto se comento por las dudas, ya que los chicos de Oracle rescatan el 
*Nico*	nombre del Package en ORACLE_SP_STRING_CALL
*Nico*			*-- Asignar el nombre de Package Oracle y es del primer parámetro
*Nico*			*-- Por ahora si un Store es Leer (siempre y cuando el store tenga la palabra leer)
*Nico*			*-- entonces tengo que poner el package, sino no.
*Nico*			If "LEER" $ Upper(This.NombreSp)
*Nico*				cmdParam.Parameters.Item("p_package").Value = Upper(This.DBInfo.DataBase)
*Nico*			Else
*Nico*				cmdParam.Parameters.Item("p_package").Value = ""
*Nico*			EndIf

		cmdParam.Parameters.Item("p_package").Value = ""
		
		*-- Asignar el nombre del SP y es del segundo parámetro
		cmdParam.Parameters.Item("p_name").Value = Upper(This.NombreSp)
		
		This.Err.Do("lvP1.Execute", cmdParam, , Upper(This.NombreSp))

		If This.IsOk
			*-- Guardar lo que retorno en el 3er parámetro (que es de salida)
			strStringCALL = cmdParam.Parameters.Item("p_llamada").Value
		EndIf
		
		#UNDEFINE ORACLE_SP_STRING_CALL

		Return Iif(This.IsOk, strStringCALL,"")
	
	EndFunc
	
	*==============================================================
	Function PrepararParameters(lcStringCALL)
		* Prepara el RecordSet para la preparar los Parameters del Command
		* Devuelve un RecordSet
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		#DEFINE ORACLE_SP_PARAM_CALL  "{CALL Parametros.Recordset_Parametros(?, ?)}"

		*--Objetos Parámetros
		Local rsParam &&Es un ADODB.Recordset
		Local cmdParam &&Es un ADODB.Command
		Local parParam &&Es un ADODB.Parameter

		rsParam = CreateObject("ADODB.Recordset")
		cmdParam = CreateObject("ADODB.Command")
		parParam = CreateObject("ADODB.Parameter")
	
		cmdParam.ActiveConnection = This.AdoConn

		*--Parametro Package
		parParam = cmdParam.CreateParameter ( "p_package", adVariant, adParamInput, , 30 )
		cmdParam.Parameters.Append(parParam)
		parParam = Null

		*--Parametro Procedure
		parParam = cmdParam.CreateParameter ( "p_name", adVariant, adParamInput, , 30 )
		cmdParam.Parameters.Append ( parParam )
		parParam = Null

		cmdParam.CommandText = ORACLE_SP_PARAM_CALL
		
*Nico*	 Esto se comento por las dudas, ya que los chicos de Oracle rescatan el 
*Nico*	nombre del Package en ORACLE_SP_STRING_CALL
*Nico*			*-- Asignar el nombre de Package Oracle y es del primer parámetro
*Nico*			*-- Por ahora si un Store es Leer (siempre y cuando el store tenga la palabra leer)
*Nico*			*-- entonces tengo que poner el package, sino no.
*Nico*			If "LEER" $ Upper(This.NombreSp)
*Nico*				cmdParam.Parameters.Item("p_package").Value = Upper(This.DBInfo.DataBase)
*Nico*			Else
*Nico*				cmdParam.Parameters.Item("p_package").Value = ""
*Nico*			EndIf

		cmdParam.Parameters.Item("p_package").Value = ""

		cmdParam.Parameters.Item("p_name").Value = Upper(This.NombreSp)

		cmdParam.Properties.Item("PLSQLRSet").Value = .T.

		rsParam = This.Err.Eval("lvP1.Execute", cmdParam)
				
		cmdParam.Properties.Item("PLSQLRSet").Value = .F.

		cmdParam = Null
		parParam = Null

		#UNDEFINE ORACLE_SP_PARAM_CALL
		   
		*--Devuelve el RecordSet para despues agregar los parametros al Cmd
		Return Iif(This.IsOk,RsParam,"")

	EndFunc

	*==============================================================
	Function EjecutarRs(lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8)
		*-- ejecuta el comando del RecordSet Oracle
		*-- Retorna el Rs
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs, lnI, lcP
		Local loAdoHandler
		
		This.AdoCmd.Properties.Item("PLSQLRSet").Value = .T.

		loRs = CreateObject("ADODB.Recordset")
		With loRs
			.CursorType = adOpenForwardOnly 	&& adOpenStatic
			.LockType = This.RsLockType
			.CursorLocation = adUseClient
			.CacheSize = This.RsCacheSize
		EndWith

		loAdoHandler = This.Global.GetAdoHandler()

		Private poAdoCmd
		poAdoCmd = This.AdoCmd

		*-- verifica si corresponde logging de invocaciones a SP
		If Not Empty(This.Global.LogSQLFile)
			This.Global.LogSQLTime = Datetime()
		EndIf

		If IsNull(loAdoHandler) && invocacion directa, sincrónica
			This.Err.Do("lvP1.Open(poAdoCmd)", loRs, , This.NombreSp)
		Else
			This.Err.Do("lvP1.RsOpen(lvP2,poAdoCmd)", loAdoHandler, loRs, This.NombreSp)
		EndIf

		*-- verifica si corresponde logging de invocaciones a SP
		If Not Empty(This.Global.LogSQLFile)
			StrToFile(Dtoc(Date()) + ' ' + Time() + "," + Substr(This.Global.Usuario,1,15) + "," + This.Global.NomApp + "," ;
					+ Proper(ForceExt(JustFname(_Vfp.ServerName),"")) + Program(1) + "," + This.NombreSp + "," ;
					+ Transform(Datetime() - This.Global.LogSQLTime) + Chr(13) + Chr(10), This.Global.LogSQLFile, 1)
		EndIf

		poAdoCmd = Null
		This.AdoCmd.Properties.Item("PLSQLRSet").Value = .F.


		Return Iif(This.IsOk,loRs,"")
	EndFunc

EndDefine
**************************************************************************************
