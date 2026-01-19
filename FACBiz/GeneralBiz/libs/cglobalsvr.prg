* CGlobalSvr.Prg
* Clase: CGlobalSvr
* Objeto con propiedades globales de la aplicacion, se instancia una sola vez
* y se pasa como parámetro en la preparación de otras clases para obtener
* información de configuración, conexiones, etc.
* El objeto a instanciar es de clase GlobalSvr (derivada de esta)
* y definido en cada aplicacion con algunas props. específicas.
* Clases genéricas para manejo de Entidades (Business Objects)

#define ObjGlobal  This
#include "GeneralBiz\Libs\GenBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class CGlobalSvr as CBase
	**********************************************************************************

	EsModoPrg = .F.  && True si invocado en modo FOX (en desarrollo)
	EsPcDesarrollo = .F.  && True si invocado en Pc de desarrollo (Prg o DLL)
	EsInvocacionT = .F. && True si invocado desde TDispatcher
	EsTransaccional = .F. && True si está en contexto transaccional
	EsAdoSincro = .f.    && True si en el INI especificó comportamiento sincrónico
	EsDllUnica = .f.     && True si en el INI especificó no usar library componentes
	UsaCustomLoader = .F. 	&& True si en el INI especificó usar CustomLoader
	ReqFormats = "" && lista de formatos posibles que requiere el invocador
	TextoUsuario = "" && info adicional para transferir nombre usuario
	Terminal = ""  && terminal desde la cual se invocó
	Usuario = ""  && usuario que inició la sesión
	PathIni = ""   && full-path de su ini (misma ubicac. que la DLL)
	NomApp = ""    && tres letras; ej. "MNL"
	AppDesarrollo = "" && en modo desarrollo FOX, la app (ej. "MNLBiz")
	LogObjOtras = ""   && si logging de objetos habilitado, otras app. a las que debe encadenar el logging
	LogObjDel = .T.   && si logging de objetos habilitado, indica si borrar log al final
	LogObjApp = ""   && si logging de objetos habilitado, la clase y método invocados
	LogObjFile = ""   && si logging de objetos habilitado, el path completo del arch 
	LogErrFile = ""   && si logging de error habilitado, el path completo del arch
	LogCallFile = ""  && si logging de invocacion habilitado, el path completo del arch
	LogCallTime = {// ::} && auxiliar para logging de invocacion: f/h de inicio
	LogSizeFile = ""  && si logging de tamaño resultados habilitado, el path completo del arch
	LogSizeMin = 0    && auxiliar para logging de tamaño resultados: tamaño mínimo en bytes para loguear
	LogSQLFile = ""   && si logging de SQL habilitado, el path completo del arch
	LogSQLTime = {// ::} && auxiliar para logging de SQL: f/h de inicio
	TradGenSha = Null
	TradGenBiz = Null
	TradAppBiz = Null
	DefaultTimeout = 0 && Time Out de cada Obj. Command en seg: ver TimeoutCmd en clase CCmd
*GL*		IsolationLevel = "READ COMMITTED" && vacio (no asigna), "READ COMMITTED", "READ UNCOMMITTED", etc.


	*===================================================================
	Procedure Init( lcClass, lcMethod, lcAppDesarrollo, lcTerminal, lcReqFormats, llEsInvocacionT, lcLogID, lcWrpClass)
		* Invocado al inicio de cada entrada a un componente COM
		* para preparar este objeto global
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo, loWScriptNetwork, lc, loApi, lcKey, lcTexto, lt, ln, lcCaller, lcSet
		Local loContext as COMSVCSLib.ObjectContext

		If not DoDefault()
			Return .f.
		EndIf

		*-- almacena props. recibidas
		If not Empty(lcAppDesarrollo) && invocado en modo FOX
			This.EsModoPrg = .T.
			This.AppDesarrollo = lcAppDesarrollo
		EndIf 
		This.Terminal = lcTerminal
		This.ReqFormats = This.ExtraerInfoReqFormats(lcReqFormats)
		This.EsInvocacionT = llEsInvocacionT
		This.EsTransaccional = llEsInvocacionT
		This.EsPcDesarrollo = File("..\..\PcDesarrollo.Xml")
		loApi = CreateObject("wwApi")
		
		*-- obtiene ubicacion arch. configuracion
		If This.EsModoPrg
			This.PathIni = FullPath("..\"+This.AppDesarrollo+"\"+This.AppDesarrollo+".Ini")
		Else
			This.PathIni = ForceExt(Strtran(Lower(_Vfp.ServerName),"lib.","biz."), "ini")
		EndIf
		
		*-- verifica la existencia del INI ...
		If !File(This.PathIni)
			This.Err.SetNew(, "Falta archivo de configuración : "+This.PathIni)
		EndIf
		
		*-- obtiene el nombre de la aplicacion		
		This.NomApp = Upper(Left(JustStem(This.PathIni),3))

		*-- asigna o verifica/inicia logging de errores
		If Empty(This.LogErrFile)
			If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogErr"),'N'),1)
				This.LogErrFile = JustPath(This.PathIni)+"\LogErr\"+lcClass+"_"+lcMethod+".xml" 
				This.Err.InitLogErr( This.LogErrFile)
			Endif 
		EndIf

		*-- asigna o verifica/inicia logging de objetos
		lcCaller = Program(Program(-1)-1)
		If Empty(This.LogObjFile)
			lcSet = Left(Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogObj"),'N'),1)
			If lcSet=='S' or lcSet=='P' && P="persistir"
				lc = Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogObjSvcs"),'')
				If Empty(lc) or lc="*" ;
						or ","+Lower(lcClass)+".*," $ ","+Lower(lc)+"," ;
						or ","+Lower(lcClass)+"."+lower(lcMethod)+"," $ ","+Lower(lc)+","
					lc = JustPath(This.PathIni)+"\LogObj\"+Iif(lcSet=='P','p-','t-')+Proper(lcClass)+"."+Proper(lcMethod);
						+"-"+padl(alltrim(str(Seconds(),10,3)),10,"0")+"("+Transform(loApi.GetCurrentThreadID())+").txt"
					If not File(lc)
						This.LogObjFile = lc
						This.LogObjApp = "(main)"
						This.LogObjDel = lcSet!='P'
						This.InitLogObj( This.LogObjFile)
					EndIf 
				EndIf 
			Endif 
		Else && invocado desde otro componente especificando LogObj
			This.LogObjApp = Upper(JustStem(_Vfp.ServerName))+"."+Proper(lcClass)+"."+Proper(lcMethod)
			This.LogObjDel = .F.  && no eliminar al terminar
		Endif 
		
		If Not Empty(This.LogObjFile)
			* esto indica a cuáles app puede transferir el logging en forma transitiva
			This.LogObjOtras = Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogObjOtras"),'')

			* inicia el logging para el CWrapper que lo invocó!
			LogObj( This.LogObjFile, lcLogID, "Init", JustFname(_Vfp.ServerName), ;
				lcWrpClass, "COM+", -1)
			
			* inicia el log para este objeto
			This.SetLogObj(This.LogObjFile, This.LogObjApp, lcCaller)
		EndIf 

		*-- verifica logging de tamaño de resultados
		This.LogSizeMin = Val(Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogSize"),'0'))
		If This.LogSizeMin > 0
			This.LogSizeFile = JustPath(This.PathIni)+"\LogSize.txt" 
		Endif 
		
		*-- verifica logging de invocaciones
		If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogCall"),'N'),1)
			This.LogCallFile = JustPath(This.PathIni)+"\LogCall.txt" 
		EndIf
		
		*-- verifica logging de invocaciones a SP
		If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "DEBUG", "LogSQL"),'N'),1)
			This.LogSQLFile = JustPath(This.PathIni)+"\LogSQL_" + Transform(Year(Date())) ;
				+ Padl(Transform(Month(Date())), 2, "0") + Padl(Transform(Day(Date())), 2, "0") + ".txt"
		EndIf
		
		*-- verifica sincronizacion de ADO
		If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "CONCURRENCIA", "AdoSincro"),'N'),1)
			This.EsAdoSincro = .t.
		Endif 
		
		*-- verifica DLL unica o uso de library components
		If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "CONCURRENCIA", "DllUnica"),'N'),1)
			This.EsDllUnica = .t.
		EndIf
		
		If 'S' == Left(Nvl(loApi.GetProfileString( This.PathIni, "COMUTIL", "CustomLoader"),'N'),1)
			This.UsaCustomLoader = .T.
		EndIf

		*-- obtiene info usuario
		If This.IsOk
			If This.EsModoPrg
				loWScriptNetwork = CreateObject("WScript.Network") 
				This.Usuario = loWScriptNetwork.UserDomain + '\' + loWScriptNetwork.UserName
				loWScriptNetwork = Null
				This.EsTransaccional = .F.  && no está en trans.
			Else
				lo = CREATEOBJECT("MTXAS.AppServer.1")
				loContext = Iif(IsNull(lo),Null,lo.GetObjectContext())
				If IsNull(loContext)
					This.Err.SetNew(, "Componente no incorporado a COM+",JustStem(_Vfp.ServerName)+"."+lcClass+" en "+This.GetCurrentHost())
				EndIf 
				If This.IsOk and not loContext.IsSecurityEnabled()
					This.Err.SetNew(, "Seguridad del componente no habilitada en COM+",JustStem(_Vfp.ServerName)+"."+lcClass+" en "+This.GetCurrentHost())
				EndIf 
				If This.IsOk 
					This.Usuario = loContext.Security.GetOriginalCallerName()
					If loContext.IsInTransaction()
						This.EsTransaccional = .t.  && no importa como fue invocado, está en trans.
					Else
						If This.EsInvocacionT
							This.Err.SetNew(, "Falta asignar el atributo 'Requiere transacción' en TDispatcher",;
								JustStem(_Vfp.ServerName)+"."+lcClass+" en "+This.GetCurrentHost())
						EndIf
					EndIf
				EndIf
				If This.IsOk and not Empty(This.TextoUsuario)
					lcTexto = This.TextoUsuario
					lt = Datetime()
					lcKey=Right(Dtos(Ttod(lt)),4)
					lc=this.GetText(lcTexto,lcKey)
					If Left(lc,4)#lcKey
						lc = Substr(Ttoc(lt,1),9,4) && ej. "1530"
						If lc<="0015" then && prueba con el dia anterior
							lcKey=Right(Dtos(Ttod(lt)-1),4)
							lc=This.GetText(lcTexto,lcKey)
						Else 
							If lc>="2355" then && prueba con el dia siguiente
								lcKey=Right(Dtos(Ttod(lt)+1),4)
								lc=This.GetText(lcTexto,lcKey)
							EndIf 
						EndIf 
					EndIf 
					If Left(lc,4)#lcKey or not "\"$lc Then
						This.Err.SetNew(, "Invocación incorrecta","Formato inválido")
					Else
						This.Usuario=Substr(lc,6)
					EndIf 
				EndIf
				loContext = Null
				lo = Null
			EndIf
		EndIf


*!*			*-- crea objetos para traducción		
*!*			If This.IsOk Then
*!*				This.TradGenBiz = CreateObject("CTradBiz", "TradGenBiz", This, "LNG", "GenBiz")
*!*				This.TradAppBiz = CreateObject("CTradBiz", "TradAppBiz", This, This.DefaultDB, This.MasterName)

*!*				If Not This.EsModoPrg && invocado en modo COM
*!*					This.TradGenSha = CreateObject("CTradBiz", "TradGenSha", This, "LNG", "GenSha")
*!*					
*!*				Else && invocado desde FOX en prueba desarrollo
*!*					If Type('goTradGenSha') = 'O'
*!*						This.TradGenSha = goTradGenSha
*!*					Else  && esto para programas de test sin aplicacion
*!*						This.TradGenSha = CreateObject("CTradBiz", "TradGenSha", This, "LNG", "GenSha")
*!*					EndIf 
*!*				EndIf 
*!*			EndIf 

	Endproc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not IsNull(This.TradAppBiz) 
			This.TradAppBiz = This.TradAppBiz.Release()   && lo creó ==> lo destruye
		EndIf 
		If Not IsNull(This.TradGenBiz) 
			This.TradGenBiz = This.TradGenBiz.Release()   && lo creó ==> lo destruye
		EndIf 
		If Not IsNull(This.TradGenSha) 
			If This.EsModoPrg and Type('goTradGenSha') = 'O'
				This.TradGenSha = Null
			Else
				This.TradGenSha = This.TradGenSha.Release()   && lo creó ==> lo destruye
			EndIf 
		EndIf 
		DoDefault()
	EndProc
	
	*===================================================================
	Function ExtraerInfoReqFormats( lcReqFormats)
		* Extrae la informacion adicional que pueda contener lcReqFormats,
		* y la conserva en propiedades de la clase.
		* Retorna el ReqFormats "puro" (primera linea)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnMemo, ln, lc
		
		If not (Chr(13) $ lcReqFormats) then
			Return lcReqFormats
		EndIf 
		
		*-- preparacion
		lnMemo = Set("Memowidth")
		Set Memowidth To 8192
		
		For ln=2 to Memlines(lcReqFormats)
			lc = Mline(lcReqFormats,ln)
			DO case
			Case Left(lc,1)=">"
				This.TextoUsuario = Substr(lc,2)
			Case Left(lc,7)="LogObj>"
				This.LogObjFile = Substr(lc,8)
			Case Left(lc,7)="LogErr>"
				This.LogErrFile = Substr(lc,8)
			EndCase 
		Next 		
		
		*-- terminacion
		Set Memowidth To lnMemo
		return Mline(lcReqFormats,1)
		
	EndProc
	
	*===================================================================
	Function CombinarInfoReqFormats( lcReqFormats, llTransit)
		* Combina varias props. de la clase con el texto puro de ReqFormats,
		* retorna el ReqFormats extendido
		* llTransit indica si el log de errores / objetos es transitivo
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		If not Empty(This.TextoUsuario)
			lcReqFormats = lcReqFormats + Chr(13) + ">" + This.TextoUsuario
		EndIf 
		If llTransit
			If not Empty(This.LogErrFile)
				lcReqFormats = lcReqFormats + Chr(13) + "LogErr>" + This.LogErrFile
			EndIf 
			If not Empty(This.LogObjFile)
				lcReqFormats = lcReqFormats + Chr(13) + "LogObj>" + This.LogObjFile
			EndIf 
		EndIf 
		Return lcReqFormats
	EndProc
	
	

	*===================================================================
	Function GetDsc( lcClaseDsc, lcDataServer, lcPrefijoSp, lnIdTemp, lcCaller)
		* Instancia y retorna un objeto DataSource
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loDsc
		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 

		loDsc = CreateObject( lcClaseDsc, This, lcDataServer, lcPrefijoSp, lnIdTemp, lcCaller)
		Return loDsc	
	Endproc

	*===================================================================
	Function GetCmd( lcDataServer, lcPrefijoSp, lcForceDatabase, lcCaller)
		* Instancia un objeto CCmd de la subclase que corresponda para el
		* servidor especificado
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcNom, loDBInfo, lcBuffer, ln, loApi, loCmd, lc

		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 
		lcNom = "DBInfo_"+lcDataServer
		loApi = CreateObject("wwApi")
		*-- la primera vez obtiene info del server
		If Not PemStatus(This, lcNom, 5)
			loDBInfo = CreateObject("DBInfo")
			loDBInfo.Server = loApi.GetProfileString( This.PathIni, lcNom, "Server")
			If IsNull(loDBInfo.Server)
				If !File(This.PathIni)
					Error "Falta el INI especificado : "+This.PathIni
				Else
					lc = Upper(FileToStr(This.PathIni))
					* todo esto es diagnóstico adicional para encontrar error 
					Do Case
					Case Len(lc)=0
						Error "Archivo INI vacío: "+This.PathIni
					Case not Upper("[DBInfo_") $ lc
						Error "Archivo no contiene bloques [DBInfo_...] : "+This.PathIni
					Case not Upper("["+lcNom+"]") $ lc
						Error "Falta definición de ["+lcNom+"] en "+This.PathIni
					Otherwise
                		Error "Error al leer definición de la base de datos: " + lcNom +;
                			Chr(13) + "Datos leidos: |" + lc + "|"
                	EndCase
				EndIf 
			EndIf			
			loDBInfo.TipoServer = loApi.GetProfileString( This.PathIni, lcNom, "TipoServer")
			loDBInfo.Database = Iif(not Empty(lcForceDatabase), lcForceDatabase,;
					loApi.GetProfileString( This.PathIni, lcNom, "Database"))
			loDBInfo.User = loApi.GetProfileString( This.PathIni, lcNom, "User")
			loDBInfo.Psw = loApi.GetProfileString( This.PathIni, lcNom, "Psw")
			This.AddProperty(lcNom, loDBInfo)
		Else
			loDBInfo = Evaluate("This."+lcNom)
		Endif

		loCmd = CreateObject("CCmd"+loDBInfo.TipoServer, This, loDBInfo, lcPrefijoSp, lcCaller)
		loCmd.TimeoutCmd = This.DefaultTimeout
		Return loCmd
	Endfunc

	*===================================================================
	Function GetBizEnt( lcClase, loRes, lcCaller)
		* Instancia un objeto BizEnt
		* Si se especifica un Res existente (ya creado por otro objeto)
		* le asigna ese, en caso contrario se crea un Res propio.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 
		If Pcount() > 1
			Return CreateObject( lcClase, This, loRes, lcCaller)
		EndIf 
		Return CreateObject( lcClase, This, NULL, lcCaller)
		
	Endfunc

	*===================================================================
	Function GetResource()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Instancia un Resource (asigna default a Recordset)
		* y le asigna info de formato de salida
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes,lcCaller
		lcCaller = Program(Program(-1)-1)

		loRes = CreateObject("CRes", This, lcCaller)
		loRes.DefaultTableType = 'R'
		loRes.SeparateRsDel = .T.
		loRes.SetReqFormats( This.ReqFormats)
		Return loRes
	Endfunc

	*===================================================================
	Function GetAdoHandler()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Si está en modo COM y la configuracion AdoSincro no es "S",
		* crea un objeto SgcAdoVB.AdoHandler para ejecuciones asincronicas
		* En caso contrario retorna NULL, para utilizar ADO sincronico internamente.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lo, loErr
		If This.EsModoPrg or This.EsAdoSincro 
			Return Null
		EndIf
		lo = This.Err.Eval('CreateObject("SgcAdoVB.AdoHandler")')
		If not This.IsOk
			ComReturnError("GetAdoHandler","No se puede instanciar SgcAdoVB.AdoHandler")
			Return null 
		EndIf 
		Return lo
	Endfunc

	*===================================================================
	Function PxyCreateObject( lcApp, lcClase)
		* Invocado -desde un Biz que corre en modo PRG-
		* para instanciar una DLL de otra aplicacion.
		* Utiliza el objeto PxyMgr que existe en el front-end para
		* obtener dinámicamente el host y CLSID
		* Requiere que en el xxxxBiz_proj.Xml esté cargada la referencia !
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lo
		
		
		If type("goApp") # 'O' && proceso de test desde Command Window
*			Wait WINDOW nowait "Invocación dinámica NO HABILITADA, utiliza componente registrado"
			Return CreateObject( lcApp+"Biz."+lcClase)
		EndIf 
		
		lo = goApp.PxyMgr.CreateObjectFromBiz( lcApp, lcClase)
		If not goApp.PxyMgr.IsOk
			This.Err.SetFrom(goApp.PxyMgr.Err)
			Return .Null.
		EndIf 
		Return lo
		
	Endfunc

	*===================================================================
	Function GetProfileString( lcGroup, lcKey)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Obtiene un string del Ini
		Local loApi, lcRet

		loApi = CreateObject("wwApi")
		lcRet = loApi.GetProfileString( This.PathIni, lcGroup, lcKey)
		loApi = Null

		Return lcRet
	Endfunc

	*===================================================================
	Function GetCurrentHost()
		* Retorna nombre del equipo en que se está instanciando
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo
		Local lcRet
		
		lo = Createobject("WScript.Network")
		lcRet = lo.ComputerName
		lo = null
		
		Return lcRet		
	Endfunc

	*===================================================================
	Function GetReportCom()
		Local loReportCom
		loReportCom = CreateObject("CrystalRptExt.ReportCom")
		loReportCom.Inicializar(This.NomApp, This.Usuario, This.Terminal)
		Return loReportCom
	EndFunc

	*===================================================================
	Hidden Function GetText( tcTexto, tcAlias)
		LOCAL lc, ln, lcRet, lnByte
		LOCAL lnClaveMul, lnClaveXor
		lc = allt(lower(tcAlias)) && case insensitive
		lnClaveMul = 21
		lnClaveXor = 11257
		do while not empty(lc)
			lnClaveMul = BITXOR(lnClaveMul, asc(lc)) && siempre de 0 a 255
			lnClaveXor = BITAND((lnClaveXor+1)*(asc(lc)+1), 0xFFFF) && de 0 a 65535
			lc = iif(len(lc)>1, subs(lc,2), "")
		enddo
		lcRet = ''
		for ln = 1 to len(tcTexto)-1 step 4
			lnByte = BITXOR( eval("0x"+subs(tcTexto, ln, 4)), lnClaveXor) / (lnClaveMul+1)
			lnClaveMul = BITAND(lnClaveMul + 59, 0xFF)  
			lnClaveXor = BITAND( BITNOT(lnClaveXor), 0xFFFF) && invierte bits
			lcRet = lcRet + CHR(IIF(BETW(lnByte,0,255), lnByte, 0))
		endfor
		return lcRet
	EndFunc

	*===================================================================

EndDefine

**************************************************************************************
Define Class DBInfo as Custom
	* Informacion de una Database
	**********************************************************************************
	Server = ""
	TipoServer = "SQL"  && SQL, ORA
	Database = ""
	User = ""
	Psw = ""
	SqlNCli = .T.	&& Define si para MS SQL Server se usa el Provider SQL Native Client
	*===================================================================
	Function GetOdbcConnStr()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcDriver
		Local lcUserInfo

		If Lower(This.User)='(auto)'
			lcUserInfo = +"Trusted_connection=Yes;"
		Else
			lcUserInfo = +"UID="+This.User+";PWD="+This.Psw+";"
		EndIf

		If This.TipoServer = "SQL"
			If This.SqlNCli
				Return "Driver={SQL Native Client};Server="+This.Server+";Database="+This.Database+";";
					+lcUserInfo
			Else
				Return "Driver={SQL Server};Server="+This.Server+";Database="+This.Database+";";
					+lcUserInfo
			EndIf
		Else
			Return "Driver={Oracle ODBC Driver};Server="+This.Server+";Database="+This.Database+";";
				+lcUserInfo
		EndIf
	EndFunc
	*===================================================================
	Function GetOledbConnStr()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcUserInfo

		If Lower(This.User)='(auto)'
			lcUserInfo = +"Trusted_connection=Yes;"
		Else
			lcUserInfo = +"UID="+This.User+";PWD="+This.Psw+";"
		EndIf

		If This.TipoServer = "SQL"
			If This.SqlNCli
				Return "Provider=SQLNCLI;Data Source="+This.Server+";Initial Catalog="+This.Database+";DataTypeCompatibility=80;MARS Connection=True;";
					+lcUserInfo
			Else
				Return "Provider=SQLOLEDB;Data Source="+This.Server+";Initial Catalog="+This.Database+";";
					+lcUserInfo
			EndIf
		Else
			Return "Provider=OraOLEDB.Oracle;Data Source="+This.Server+";";
				+lcUserInfo
		EndIf
	EndFunc
	*===================================================================

EndDefine 
**************************************************************************************
