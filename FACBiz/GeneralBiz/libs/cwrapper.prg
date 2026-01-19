* CWrapper.Prg
* Clases base para Interfaz Publica de entidades
* y clase TDispatcher (transaccional)

#include "GeneralBiz\Libs\GenBiz.H"
#Include "GeneralSha\Libs\Comun.H"

#Define MIN_SIZE_ZIPRESULT    4096       && cant. minima de bytes (para zipear si excede)

**************************************************************************************
Define Class CWrapper As Session	&& NO es CBase! no mantiene estado
	**********************************************************************************

	* Propiedades de uso interno
	Protected Err
	Err = NULL   
	Protected BizEnt
	BizEnt = Null
	Protected Global
	Global = Null
	Protected EsTransaccional
	EsTransaccional = .F.
	Protected ZipResult
	ZipResult = .F.
	Protected ClaseBizEnt  && para uso en TDispatcher EXCLUSIVAMENTE
	ClaseBizEnt = ""
	Protected AppDesarrollo
	AppDesarrollo = ""
	Protected LogObjID
	LogObjID = ""
	Protected LogObjFile
	LogObjFile = ""
	Protected LogObjDel
	LogObjDel = .f.
	Protected LogObjSec
	LogObjSec = 0
	
	EntryPoint = ""

	*==============================================================
	Function Init( lcAppDesarrollo)
		* Preparacion 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not Empty(lcAppDesarrollo) && invocado desde FOX en prueba desarrollo
			This.AppDesarrollo = lcAppDesarrollo  && ej. "MNLBiz"
		Else						  && invocado en modo COM (compatible o requiere trans)
			Sys(2339,0) && Ver Q258736: Multi-Threaded DLL Slow to Release Connection under MTS. 
		EndIf 

		DO _Cbase_PrepSession  && prepara sets de sesion
		
		This.LogObjID = Sys(2015)

		If InList(_Vfp.StartMode,2,3,5)  && COM server: manejo global de errores
			&& NOTA: esto actua sólo si la clase principal no tiene defido el evento Error
			On Error do _COlePublic_Error with Program(), Lineno(),null
		EndIf 
		
		*NOTA: No asignar estado acá, sino al iniciar cada invocación!
	EndFunc 

	*==============================================================
	Proc ReleaseMembers( ) && debe ser publico
		* Libera referencias a los objetos que contiene.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not IsNull(This.BizEnt)
			This.BizEnt = This.BizEnt.Release()
		EndIf 
		If not IsNull(This.Global)
			This.Global = This.Global.Release()
		EndIf 
		If not Empty(This.LogObjFile)
			This.LogObjSec = LogObj( This.LogObjFile, This.LogObjId, "Rele", JustFname(_Vfp.ServerName), ;
				This.Class, Iif(Vartype(This.Err)='O',Iif(This.Err.Value==0,"Ok","Err!"),"??"), This.LogObjSec)
		EndIf 
		This.Err = Null
	Endproc

	*===================================================================
	Procedure Destroy   && para finalizar el log
		DoDefault()

		If not Empty(This.LogObjFile)
			If This.LogObjDel
				Delete File (This.LogObjFile)
			Else
				LogObj( This.LogObjFile, This.LogObjId, "Dest", JustFname(_Vfp.ServerName), ;
					This.Class, "x", This.LogObjSec)
			EndIf 
		EndIf 
	EndProc
	*==============================================================
	Protected Function IniciarInvocacion( lcTerminal,lcReqFormats)
		* Procesamiento inicial en la invocacion de cada método
		* Instancia el objeto de negocios y lo prepara
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes, lcMethod, lnMemo, ln, lc
		

		*-- crea objetos propios
		This.Err = CreateObject("Err", This.Class)
		lcMethod = Program(Program(-1)-1)
		lcMethod = Substr(lcMethod, RAt('.',lcMethod)+1)

		*-- obtiene y quita opciones presentes en ReqFormats
		* procesa: (z)TS.ATT
		If Left(lcReqFormats,3) = "(z)"
			This.ZipResult = .t.
			lcReqFormats = Substr(lcReqFormats,4)
		EndIf 
		
		*-- crea el objeto global
		This.LogObjSec = Int(Seconds())
		This.Global = CreateObject("GlobalSvr", This.Class, lcMethod, This.AppDesarrollo, ;
			lcTerminal, lcReqFormats, This.EsTransaccional, This.LogObjID, This.Class)
		If not This.Global.IsOk
			This.Err.SetFrom( This.Global.Err)
			Return .f.
		EndIf
		This.LogObjFile = This.Global.LogObjFile
		This.LogObjDel = This.Global.LogObjDel

		*-- verifica si corresponde logging de invocaciones
		If not Empty(This.Global.LogCallFile)
			This.Global.LogCallTime = Datetime()
			StrToFile(dtoc(Date())+' '+Time()+","+Substr(This.Global.Usuario,1,15)+",";
				+Proper(This.Class+"."+lcMethod);
				+",Ini"+Chr(13)+Chr(10), ;
				This.Global.LogCallFile,1)
		EndIf 
		
		
		*-- inicia entidad principal
		If not This.ClaseBizEnt == "-none-"
			With This.Global
				This.BizEnt = .GetBizEnt(;
					Iif(Empty(This.ClaseBizEnt),"Biz"+This.Class,This.ClaseBizEnt))
			EndWith			
		EndIf 
		
		*-- conserva clase/metodo principal
		If InList(_Vfp.StartMode,2,3,5)  && COM server
			This.EntryPoint = This.Class+Proper(Program(1))
		Else
			This.EntryPoint = Proper(Program(Program(-1)-1))
		EndIf 
		Return .t.
	EndFunc 

	*==============================================================
	Protected Function RetornarResultado( lcXmlErrNoUsado, lcResult)
		* Procesamiento inicial en la invocacion de cada método
		* Instancia el objeto de negocios y lo prepara
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo, loContext, lcMethod, lcZip, lnLenSinZip
		Local lcResult

		*-- si no hubo error previo (en IniciarInvocacion) verif. error en BizEnt
		If This.IsOk And Not IsNull(This.BizEnt) and Not This.BizEnt.IsOk
			This.Err.SetFrom( This.BizEnt.Err, This.BizEnt.Err.Value)
		EndIf 
		If This.IsOk and Vartype(lcResult)#'C'
			This.Err.SetNew(, "Retorno inválido de "+ForceExt(JustFName(_Vfp.ServerName),This.Class)+" sin informar error")
		EndIf 
		
		*-- si corresponde zipea el resultado
		lcZip = "norm"
		lnLenSinZip = Len(lcResult)
		If This.IsOk and This.ZipResult and lnLenSinZip >= MIN_SIZE_ZIPRESULT
			With CreateObject("CRes")
				lcResult = .Compress( lcResult)
				If not .IsOk
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
			lcZip = "zip"
		EndIf

		*-- verifica si corresponde logging de invocaciones
		If not Empty(This.Global.LogCallFile)
			lcMethod = Program(Program(-1)-1)
			lcMethod = Substr(lcMethod, Rat('.',lcMethod)+1)
			StrToFile(dtoc(Date())+' '+Time()+","+Substr(This.Global.Usuario,1,15)+",";
				+Proper(This.Class+"."+lcMethod);
				+",Fin,"+Transform(Datetime()-This.Global.LogCallTime)+Chr(13)+Chr(10),;
				This.Global.LogCallFile,1)
		EndIf 

		*-- verifica si corresponde logging de tamaño de resultados
		If not Empty(This.Global.LogSizeFile) and This.IsOk and lnLenSinZip>This.Global.LogSizeMin
			lcMethod = Program(Program(-1)-1)
			lcMethod = Substr(lcMethod, Rat('.',lcMethod)+1)
			StrToFile(dtoc(Date())+' '+Time()+","+Substr(This.Global.Usuario,1,15)+",";
				+This.Global.NomApp+","+Proper(This.Class+"."+lcMethod);
				+","+lcZip+","+Transform(lnLenSinZip)+","+Transform(Len(lcResult))+Chr(13)+Chr(10),;
				This.Global.LogSizeFile,1)
		EndIf 
		
		*-- recupera info error y destruye objetos contenidos
		If Not This.IsOk
			lcResult = Chr(255)+This.Err.GetObjXml()
		EndIf
		This.ReleaseMembers()
		
		*-- libera el objeto (stateless) y la transaccion si existe
		lo = CREATEOBJECT("MTXAS.AppServer.1")
		loContext = lo.GetObjectContext()
		If not IsNull(loContext) 
			If Asc(lcResult) # 255   && Ok
				loContext.SetComplete()
			Else
				loContext.SetAbort()
			EndIf 
		EndIf 
		loContext = NULL
		lo = NULL 
		Return lcResult
	EndFunc 
	
	*==============================================================
	Procedure Error(lnError,lcMethod,lnLine)
		* Manejo de error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcMessage

		If InList(_Vfp.StartMode,2,3,5)  && en modo COM aborta
			do _COlePublic_Error with sys(16,Program(-1)-1), lnLine, this
		Else
			lcMessage = "Error "+Transform(Error())+": "+Message()+Chr(13)+Chr(13);
				+"en "+This.EntryPoint+", "+sys(16,Program(-1)-1)+" (line "+Transform(lnLine)+")"
			MessageBox(lcMessage,0,"Error en ejecución del módulo Biz (en modo PRG)")
			Keyboard '{F8}' CLEAR
			Set Step On 
			Retry
		EndIf 
	EndProc 

EndDefine 

**************************************************************************************
Define Class InfoDll As Session OlePublic
* Clase con información sobre la DLL
**************************************************************************************
	*===================================================================
	Function VersionDll()
	* Retorna version de la DLL
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local laVec[15]
		If AGetFileVersion(laVec,_Vfp.ServerName) > 4
			Return laVec[4]
		EndIf 
		Return '???' 
	EndFunc 
	
	*===================================================================
	*Mantis 33226: Agregar versionado a DLLs - Bianca Castro - Baufest - 29/01/2020
	*Se agrega este metodo para obtener la descripción del archivo DLL que contiene el numero de version con que se desplego
	*Ej: Versión 3.18.1.2
	Function DescriptionDll()
	* Retorna descripción de la DLL
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local laVec[15]
		If AGetFileVersion(laVec,_Vfp.ServerName) > 3
			Return laVec[3]
		EndIf 
		Return '???' 
	EndFunc 	
	
	*===================================================================
	Function VersionVFP()
	* Retorna version de VFP en uso
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Version()
	EndFunc 

	*===================================================================
	Function CurrentInfo()
	* Retorna información del usuario que invoca y el server en que ejecuta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo, loContext, lcUser, lcRet
		
		lo = CREATEOBJECT("MTXAS.AppServer.1")
		loContext = Iif(IsNull(lo),Null,lo.GetObjectContext())
		If IsNull(loContext)
			lcUser = "??? (Componente no incorporado a COM+)"
		Else 
			If not loContext.IsSecurityEnabled()
				lcUser = "??? (Seguridad del componente no habilitada en COM+)"
			Else
				lcUser = loContext.Security.GetOriginalCallerName()
			EndIf 
		EndIf 
		loContext = null
		lo = null
		lcRet = "User="+lcUser+Chr(13)

		lo = Createobject("WScript.Network")
		lcRet = lcRet+"Host="+lo.ComputerName+Chr(13)
		lo = null

		lo = Createobject("ADODB.Connection")
		lcRet = lcRet+"ADO version="+lo.version+Chr(13)
		lo = null
		
		lcRet = lcRet+"ProgCache="+Sys(3065)+Chr(13)
		
		Return lcRet
	EndFunc 

	*===================================================================
	Function ListarXmlBuild()
	* Retorna el XML de Build incluido en el componente
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcFile
		
		lcFile = JustStem(_Vfp.ServerName) + "_Build.xml"
		If Not File(lcFile)
			lcFile = JustStem(_Vfp.ServerName) + ".vfpbuild"
			If Not File(lcFile)
				Return Null
			EndIf
		EndIf
		Return FileToStr(lcFile)
	EndFunc
	
EndDefine 

**************************************************************************************
Define Class CTDispatcher As CWrapper 
**************************************************************************************
#define MQ_RECEIVE_ACCESS		1
#define MQ_SEND_ACCESS			2
#define MQ_DENY_NONE			0

#define MQ_NO_TRANSACTION       NULL
#define MQ_MTS_TRANSACTION      1
#define MQ_SINGLE_MESSAGE       3

	EsTransaccional = .T.

	*===================================================================
	Function Invocar(lcTerminal,lcReqFormats,lnIdTemp, lcMsgBts, lcClaseBizEnt,lcMetodo,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnCantPar, lcStrPar, lcResult, lcBloqueIni, llComprimirMsgBts
		Local lc, loErr, lcQPathName, lnQExpires
		Local loXml as MSXML2.DOMDocument30
		Local loQInfo as MSMQ.MSMQQueueInfo
		Local loQueue as MSMQ.MSMQQueue
		Local loQMsg as MSMQ.MSMQMessage
		Local lnTrans

		*-- prepara la invocacion
		This.ClaseBizEnt = lcClaseBizEnt
		This.IniciarInvocacion(lcTerminal,lcReqFormats)

		*-- reasigna clase/metodo principal
		This.EntryPoint = Substr(lcClaseBizEnt,4)+"."+lcMetodo

		*-- valida
		If This.IsOk and not PemStatus(This.BizEnt,lcMetodo,5)
			This.Err.SetNew(,"No existe el método",lcMetodo)
		EndIf 

		*-- arma string de parámetros e invoca
		If This.IsOk
			lnCantPar = pcount()-6
			lcStrPar = ""
			If lnCantPar > 0
				For ln=1 to lnCantPar
					lcStrPar = lcStrPar+",@lvP"+Transform(ln)
				Next 
				lcStrPar = Substr(lcStrPar,2)
			EndIf
			This.BizEnt.IdTemp = lnIdTemp
			*-- acá la invocación
			lc = "lcResult = This.BizEnt."+lcMetodo+"("+lcStrPar+")"
			&lc

		EndIf 

		*=== Si hay mensaje BizTalk Server para enviar, lo envia
		If not Empty(lcMsgBts) and This.IsOk and This.BizEnt.IsOk
			*lcBloqueIni = Iif(Left(lcMsgBts,7)="BTS2004","BIZTALK2004","BIZTALK")
			lcBloqueIni = Iif(Left(lcMsgBts, 7) = "BTSFILE", "BIZTALKFILE", Iif(Left(lcMsgBts, 7) = "BTS2004", "BIZTALK2004", "BIZTALK"))
			lcQPathName = This.Global.GetProfileString( lcBloqueIni, "QPathName")
			lnQExpires = Nvl(Val(This.Global.GetProfileString( lcBloqueIni, "QExpires")),0)
			llComprimirMsgBts = Iif(Substr(lcMsgBts,8,3) = "(Z)", .T., .F.)
			loErr = CreateObject("Err")
			
			*-- preparo el mensaje
			If This.IsOk
				lcMsgBts = Substr(lcMsgBts,12) && saltea "BTSxxxx" y "(X)"

				*-- verifica si debe reemplazar campos
				loXml = This.BizEnt.DoReplaceFieldsBts( lcMsgBts)
				If This.BizEnt.IsOk
					If Not IsNull(loXml)    && hay reemplazos
						lcMsgBts = loXml.xml
					EndIf
				Else
					This.Err.SetFrom(This.BizEnt.Err)
				EndIf
				loXml = Null
			EndIf
			
			If This.IsOk
				If lcBloqueIni = "BIZTALKFILE"
					*-- El archivo se graba en la carpeta temporal porque el StrToFile graba en modo compartido
					*-- y esto trae problemas con Biztalk
					Local lcTmpFileName, lcFileName
					
					*-- Arma el nombre del archivo con el path completo temporal y de Biztalk
					lcTmpFileName = ["] + ForceExt(Addbs(Sys(2023))+ "SGC-Envelope" + Sys(2015), "txt") + ["]
					lcFileName = ["] + Addbs(lcQPathName) + JustFname(lcTmpFileName) + ["]

					*-- Graba el archivo con encoding Unicode en la carpeta temporal
					StrToFile(Strconv(lcMsgBts,12), lcTmpFileName, 2)

					*-- Copia el archivo generado a la carpeta de Biztalk
					Copy File &lcTmpFileName To &lcFileName
					If Not File(lcFileName)
						This.Err.SetNew( , "Error al generar el archivo para Biztalk", lcMetodo)
					EndIf

					*-- Borra el archivo temporal
					Delete File &lcTmpFileName
				Else
					*-- prepara la cola MSMQ
					loQInfo = CreateObject("MSMQ.MSMQQueueInfo")
					loQMsg = CreateObject("MSMQ.MSMQMessage")
					*-- 2010-01-20 - GL - Se modifica por limitacion de MSMQ, no se puede enviar mensajes a maquinas
					*-- de distinto dominio definiendo el PathName, hay que definir el FormatName completo
					*-- loQInfo.PathName = lcQPathName
					loQInfo.FormatName = lcQPathName
					*-- FIN 2010-01-20 - GL
					*------- se conecta en modo "receive" para verificar cola disponible
					* Esto queda anulado a partir de la reunión del 2002.06.12
					* (Victor Stoljemberg, Raul Pacheco, Mauricio Lorenzon, José Marcenaro)
					*lc = "lvP1.Open("+Transform(MQ_RECEIVE_ACCESS)+","+Transform(MQ_DENY_NONE)+")"
					*loQueue = loErr.Eval(lc, loQInfo)
					*If loErr.Value # 0
					*	This.Err.SetFrom( loErr)
					*Else
					*	loQueue.Close
					*	loQueue = null
					*EndIf 
					*------------------------------------
					If This.IsOk
						lc = "lvP1.Open("+Transform(MQ_SEND_ACCESS)+","+Transform(MQ_DENY_NONE)+")"
						loQueue = loErr.Eval(lc, loQInfo)
						If loErr.Value # 0
							This.Err.SetFrom( loErr)
						EndIf 
					EndIf

					*-- prepara el mensaje para MSMQ
					If This.IsOk
						Comprop(loQMsg, "PUTREF", 1)
						*-- controlo si hay que comprimir el mensaje
						If llComprimirMsgBts
							loQMsg.Label = "(Z)SGC-Envelope"
							loQMsg.Body = CreateBinary(This.Compress(lcMsgBts))
						Else
							loQMsg.Label = "SGC-Envelope"
							loQMsg.Body = lcMsgBts
						EndIf
						If not Empty(lnQExpires)
							loQMsg.MaxTimeToReceive = lnQExpires  && pasada esa cant. de segundos expira
						EndIf 
					EndIf

					*-- envia el mensaje a MSMQ
					If This.IsOk
						&& asigna flag de como manejar transacciones, para el caso de ejecucion en PRG
						lnTrans = Iif(This.Global.EsTransaccional, MQ_MTS_TRANSACTION, MQ_SINGLE_MESSAGE)
						If not loErr.Do("lvP1.Send( lvP2, "+Transform(lnTrans)+")", loQMsg, loQueue)
							This.Err.SetFrom( loErr)
						EndIf 
						loQueue.Close
					EndIf 

					loQMsg = null
					loQueue = null
					loQInfo = null
				EndIf
			EndIf
		EndIf 

		*-- procesa y retorna el resultado
		Return This.RetornarResultado('', lcResult)
	EndFunc
	*===================================================================
	Hidden Function Compress(lcString)
		* Comprime un string invocando a ZLIB (ver http://www.gzip.org/zlib/ )
		* Requiere tener disponible ZLIB32.DLL
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnSize, lnAuxSize, lcDll, loErr
		Private pcReturn, pnRetLen, pcSource  && para pasarlos a Err.Eval
		Local lcRet, loSB

		*-- preparación
		This.Err.Reset
		loErr = CreateObject("Err")
		lcDll = "ZLIB32.DLL"
		
		Declare integer compress in (lcDll) as ZLibCompress ;
			string @ Dest, long @ DestLen, ;
			string @ Src, long SrcLen
	
		*-- realiza la compresion y valida errores
		lnSize = Len(lcString)
		
		*-- Controlo que no supere 16777184 para que no de el error String is too long to fit
		lnAuxSize = lnSize + 100
		If lnAuxSize > 16777184
			loSB = CreateObject("cStringBuilder")
			With loSB
				DO While lnAuxSize > 16777184
					.Append(Space(16777184))
					lnAuxSize = lnAuxSize - 16777184
				EndDo
				If lnAuxSize <> 0
					.Append(Space(lnAuxSize))
				EndIf
				pcReturn = .GetString()
			EndWith
			loSB = Null
		Else
			pcReturn = Space(lnAuxSize)
		EndIf
		
		pnRetLen = Len(pcReturn)
		pcSource = lcString
		ln = loErr.Eval("ZLibCompress( @pcReturn, @pnRetLen, @pcSource, Len(pcSource))")
		If loErr.Value # 0
			This.Err.SetNew(ln,"Error al comprimir: ZLIB32.DLL")
			Return Null
		EndIf 
		If ln # 0
			This.Err.SetNew(ln,"Error "+Transform(ln)+" al comprimir")
			Return Null
		EndIf 
		lcRet = Left(pcReturn, pnRetLen)

		Return lcRet
	EndFunc 
	*===================================================================
	
*!*		*===================================================================
*!*		Function VerificarBizTalkQueue()
*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local ln, lnCantPar, lcStrPar, lcResult
*!*			Local lc, loErr, lcQPathName, lnQExpires
*!*			Local loXml as MSXML2.DOMDocument30
*!*			Local loQInfo as MSMQ.MSMQQueueInfo
*!*			Local loQueue as MSMQ.MSMQQueue
*!*			Local loQMsg as MSMQ.MSMQMessage
*!*			

*!*			*-- prepara la invocacion
*!*			This.ClaseBizEnt = "-none-"
*!*			This.IniciarInvocacion("","*")

*!*			*=== verifica existencia de la cola en MSMQ
*!*			If This.IsOk 

*!*				lcQPathName = This.Global.GetProfileString( "BIZTALK", "QPathName")
*!*				loErr = CreateObject("Err")
*!*				
*!*				*-- prepara la cola MSMQ
*!*				If This.IsOk
*!*					loQInfo = CreateObject("MSMQ.MSMQQueueInfo")
*!*					loQMsg = CreateObject("MSMQ.MSMQMessage")
*!*					loQInfo.PathName = lcQPathName

*!*					*------- se conecta en modo "receive" para verificar cola disponible
*!*					lc = "lvP1.Open("+Transform(MQ_RECEIVE_ACCESS)+","+Transform(MQ_DENY_NONE)+")"
*!*					loQueue = loErr.Eval(lc, loQInfo)
*!*					If loErr.Value # 0
*!*						This.Err.SetFrom( loErr)
*!*					Else
*!*						loQueue.Close
*!*					EndIf 
*!*				EndIf 
*!*				loQMsg = null
*!*				loQueue = null
*!*				loQInfo = null
*!*				
*!*			EndIf 

*!*			*-- procesa y retorna el resultado
*!*			return This.RetornarResultado( '', 'Ok')
*!*		EndFunc
	
EndDefine 

**************************************************************************************
Procedure _COlePublic_Error( lcProgram, lnLine, loWrapper)
	* Procesa ON ERROR en componente OLEPUBLIC
	* Realiza una cancelación de emergencia (solo el SetAbort, e informa err)
	* Este código sólo se invoca en modo COM (no PRG)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
	Local lcSource, lcMessage, lo, loApi, loContext


	*-- prepara info de error	
	lcSource = lcProgram+" (line "+Transform(lnLine)+")"
	lcMessage = "ERR "+Transform(Error())+": "+Message()
	loApi = CreateObject("wwApi")

	*-- si tiene referencia al wrapper, libera sus objetos
	If Vartype(loWrapper)='O' 
		if PemStatus(loWrapper,"EntryPoint",5)
			lcSource = loWrapper.EntryPoint+", "+lcSource
		EndIf 
		if PemStatus(loWrapper,"ReleaseMembers",5)
			loWrapper.ReleaseMembers()
		EndIf 
	EndIf 

	*-- envía mensaje al EventLog
	loApi.WriteLogEvent( Proper(JustStem(_Vfp.ServerName)), ;
		Chr(13)+lcMessage+Chr(13)+"en "+lcSource, 1, 0, 0)
	loApi = null
	
	*-- libera el objeto (stateless) y la transaccion si existe
	lo = CREATEOBJECT("MTXAS.AppServer.1")
	loContext = lo.GetObjectContext()
	If not IsNull(loContext) 
		loContext.SetAbort()
	EndIf 
	loContext = NULL
	lo = NULL 
	
	*-- cancela con error
	ComReturnError( lcSource, lcMessage)
	

EndProc
*==============================================================


