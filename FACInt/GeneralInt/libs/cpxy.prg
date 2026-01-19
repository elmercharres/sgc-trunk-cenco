* Clase: Pxy
* Objetos Proxy para acceso "desconectado" a clases Biz...
* Creados por GlobalCli, que les agrega las props. publicas del objeto Biz
* al que mapean.
* En cada invocacion a CallBiz / CallBizNew se envian y reciben las propiedades
* tanto publicas (se guardan en props. del objeto) como privadas (se conserva
* el Xml sin parsear, para enviarlo de vuelta en sucesivas invocaciones)

#Include "GeneralSha\Libs\Comun.H"

Do progs\main   && para pruebas

Define class CPxy as CBase

	Sistema = ""
	ClaseEnt = ""
	SvcName = ""
	SvcUrl = ""
	IsNet = .f.		&& [JMarcenaro/Sgc4] 
	Host = ""		&& [JMarcenaro/Sgc4] 

	*===================================================================
	Procedure Init( lcSistema, lcClaseEnt, lcSvcName, lcSvcUrl)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcHost   && [JMarcenaro/Sgc4]
		
		If not DoDefault()
			Return .F.
		EndIf 
		This.Sistema = lcSistema
		This.ClaseEnt = lcClaseEnt
		This.SvcName = lcSvcName
		This.SvcUrl = lcSvcUrl
		* [JMarcenaro/Sgc4] agregado desde acá
		If (lcSistema == "" or lcSistema == goApp.MasterId) 
			this.IsNet = goApp.MasterIsNet
			this.Host = goApp.MasterHost
		Else
			If goApp.PxyMgr.GetAppOrDefault(lcSistema, @lcHost)
				this.IsNet = Left(lcHost,5) == "[net]"
				this.Host = Iif(this.IsNet, Trim(Substr(lcHost,6)), lcHost)
			EndIf 
		EndIf 
		* hasta acá
	EndProc

	*===================================================================
	Procedure Prepare()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return .T.
	EndProc

	*==============================================================
	Proc ReleaseMembers()
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		DoDefault()
	EndProc

	*===================================================================
	Function Invocar( lvRes, lcMetodo,lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Instancia e invoca al objeto de negocios.
		* Si se especifica un objeto resource en lvRes, le carga los datos retornados
		* Si se especifica un formato de salida en lvRes (ej. "TS.ATT") lo pasa 
		* al método invocado.
		* Retorna el valor retornado por el método correspondiente del Biz object
		* (con su correspondiente tipo)
		* IMPORTANTE: siempre debe testearse el .Err de este objeto (no el valor
		* retornado) ya que la falla puede haberse dado en la invocación.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnCantPar
		Local loRet
		
		*-- preparacion
		This.Err.Reset()
		
		lnCantPar = Pcount() - 2
		If Not Empty(This.SvcName)
			ln = Rat(".", this.SvcName)
			If ln <= 1 then
				This.Err.SetNew(,"Valor incorrecto en SvcName: "+this.SvcName)
				Return .F.
			EndIf
			If lnCantPar > 1
				This.Err.SetNew(, "Error en cantidad de parámetros, los servicios solo aceptan un solo parámetro de tipo XMLDOM.")
				Return .F.
			EndIf
			loRet = This.InvocarSvc( lvRes, lcMetodo, lnCantPar, lvP1)
		Else
			If Not Empty(This.SvcUrl)
				If lnCantPar > 1
					This.Err.SetNew(, "Error en cantidad de parámetros, los servicios solo aceptan un solo parámetro de tipo XMLDOM.")
					Return .F.
				Else
					loRet = This.InvocarWebSvc( lvRes, lcMetodo, lnCantPar, lvP1)
				EndIf
			Else
				* [JMarcenaro/Sgc4] se reemplaza esto:
				* loRet = This.InvocarCom( lvRes, lcMetodo, lnCantPar, lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
				* ...por esto:
				If This.IsNet
					loRet = This.InvocarNet( lvRes, lcMetodo, lnCantPar, lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
				Else 
					loRet = This.InvocarCom( lvRes, lcMetodo, lnCantPar, lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)		
				EndIf 
				* hasta acá
			EndIf
		EndIf
		
		Return loRet
	EndProc

	*===================================================================
	Function InvocarCom( lvRes, lcMetodo, lnCantPar, lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Realiza la invocacion a un componente COM
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lcExpCall, lcReqFormats, loRes, lcComServer
		Local loEntidad, lcXmlErr, lcResult, loErr, lcTerminal, lcFile
		Local lcOnErr, llModoPrg, loCrono, lcClaseMet, lnLen, lcSize
		Local lcSistEmul, lcClaseEmul, lcMetodoEmul, lcRetEmul, lc, laVec(1)
		Local loMouse
		
		*-- preparacion
		lcReqFormats = Iif(Vartype(lvRes)='C', lvRes, "DS.ADO")
		loRes =Iif(Vartype(lvRes)='O', lvRes, Null)
		lcTerminal = Left(Sys(0),Rat(" # ",Sys(0))-1)
		lcClaseMet = This.ClaseEnt+"."+lcMetodo
		
		*-- verifica si hay emulación
		lcSistEmul = Iif(Empty(This.Sistema),goApp.MasterId, Upper(This.Sistema))
		lcClaseEmul = This.ClaseEnt
		lcMetodoEmul = lcMetodo
		lcRetEmul = goApp.PxyMgr.VerificarEmul(@lcSistEmul, @lcClaseEmul, @lcMetodoEmul)
		If not goApp.PxyMgr.IsOk
			This.Err.SetFrom( goApp.PxyMgr.Err)
		EndIf 

		*-- verifica si quiere debugging del XML enviado
		If This.IsOk and vartype(lvP1)="C" and Left(lvP1,2)="<?";
				and (goApp.DebugXmlParam = '*' or Atc(lcClaseMet,goApp.DebugXmlParam) > 0)

			*-- graba a file y lo informa en pantalla 
			lcFile = "Temp\Param_"+Strtran(lcClaseMet,".","_")+".xml"
			StrToFile( lvP1, lcFile)
			ln = At(Chr(13),lvP1,14)
			MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Iif(ln#0,Left(lvP1,ln+1)+"...",lvP1),;
					0,"Parametro XML de "+lcClaseMet)
		EndIf
		
		*-- verifica tipo de formato a solicitar para cargar el resource
		loMouse = CreateObject("MouseWait")  && establece mouse de espera
		loCrono = goApp.IniciarCrono("Pxy.Invocar", lcClaseMet)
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
		EndIf
		
		*-- agrega opcion para permitir zipear el resultado
		If goApp.AnchoBanda > 0 and Left(lcReqFormats,1)#'('
			lcReqFormats = "(z)"+lcReqFormats
		EndIf 

		*-- arma expresion para invocar
		If This.IsOk and IsNull(lcRetEmul)
			lcExpCall = "loEntidad."+lcMetodoEmul+"(@lcXmlErr,lcTerminal,lcReqFormats"
			For ln=1 to lnCantPar
				lc = "lvP"+tran(ln)
				*-- si el param. viene envuelto en un ParamInfo, extrae su valor
				If Type(lc)="O"
					lvValue = Evaluate(lc)
					If AClass("laVec", lvValue) >= 2 AND Upper(laVec(1))="PARAMINFO"
						Store lvValue.Value to (lc)
					Else
						This.Err.SetNew(-1,"Parámetros de tipo objeto no implementados")
						Exit
					EndIf 
				EndIf 
				lcExpCall = lcExpCall+","+lc
			Next
			lcExpCall = lcExpCall+")"
		EndIf 

		*-- instancia en forma remota el objeto Entidad
		If This.IsOk and IsNull(lcRetEmul)
			loEntidad = goApp.PxyMgr.CreateObject( lcSistEmul, lcClaseEmul, @llModoPrg)
			*-- si falla una vez, espera y reintenta por si fue falla de conectividad
			If goApp.PxyMgr.Err.Value # 0
				Declare Sleep in Win32Api long Delay
				Sleep(1000)
				doevents
				Sleep(1000)
				doevents
				loEntidad = goApp.PxyMgr.CreateObject( lcSistEmul, lcClaseEmul, @llModoPrg)
				If goApp.PxyMgr.Err.Value # 0
					This.Err.SetFrom( goApp.PxyMgr.Err)
				EndIf 
			EndIf 
		EndIf
	
		*-- invoca al método de la clase que corresponda, recupera info error
		If This.IsOk 
			If not IsNull(lcRetEmul)  && retorno del emulador
				lcResult = lcRetEmul
			Else
				Doevents 
				lcXmlErr = ""
				lcOnErr = On("Error")
				*--  invoca
				PRIVATE  pnCantErr, paVecErr
				Dimension paVecErr[1,7]
				pnCantErr = 0
				If llModoPrg && DLL en modo PRG => cancelar si error!
					On Error
				Else
					On ERROR pnCantErr = AError(paVecErr)
				EndIf 
				lcResult = &lcExpCall
				Doevents
				On ERROR &lcOnErr
				loEntidad = Null   && no invocar a Release!!! porque es stateless
				goApp.RegistrarCrono( loCrono, "Retorno de método COM")
				*-- run-time error en la ejecución
				If pnCantErr > 0
					DO case
					Case llModoPrg
						This.Err.SetNew( paVecErr[1,1],paVecErr[1,2],paVecErr[1,3],;
							This.ClaseEnt+"."+lcMetodo)
					Case paVecErr[1,1] = 1426 and Left(Nvl(paVecErr[1,3],"???"),8)="80070005"
						This.Err.SetNew( , "No puede instanciarse el objeto - Verifique permisos",;
							Iif(Empty(This.Sistema),"","("+This.Sistema+") ")+This.ClaseEnt)
					Otherwise 
						This.Err.SetNew( Nvl(paVecErr[1,7],-1),Iif(Empty(paVecErr[1,3]),Transform(paVecErr[1,2]),paVecErr[1,3]),paVecErr[1,4],;
							This.ClaseEnt+"."+lcMetodo)
					EndCase
				EndIf 
			EndIf 
		EndIf 
		loEntidad = Null   && no invocar a Release!!! porque es stateless
				
		If This.IsOk 
			*-- recupera info error
			Do Case
				*-- error retornado en lcResult (XML)
				Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
					With CreateObject("CGenXml")
						loErr = .XmlToObject(Substr(lcResult,2), CreateObject("Err"))
						If .lError
							This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
						Else
							loErr.Msg = Strtran(loErr.Msg,"[#1]","Intente nuevamente.")
							This.Err.SetFrom( loErr, loErr.Value)
						EndIf
					EndWith  

				*-- resultado zipeado
				Case Asc(lcResult) = 254    && chr(254) indica que viene comprimido
					lnLen = Len(lcResult)
					With CreateObject("CRes")
						lcResult = .Uncompress( lcResult)
						If .Err.Value # 0
							This.Err.SetFrom( .Err)
						EndIf 
					EndWith
			EndCase 
		EndIf
		
		*-- verifica si quiere debugging del retorno de proxy
		If This.IsOk and (goApp.DebugPxyReturn = '*' or Atc(lcClaseMet,goApp.DebugPxyReturn) > 0)
			*-- graba a file, muestra en pantalla y da opción de suspender
			lcFile = "Temp\Return_"+Strtran(lcClaseMet,".","_")+".xml"
			StrToFile( lcResult, lcFile)
			lcSize = Transform(Len(lcResult))+" bytes"
			If not Empty(lnLen)
				lcSize = lcSize+", viajaron "+Transform(lnLen)
			EndIf 
			ln = At(Chr(13),lcResult,14)
			loMouse = Null   && restablece mouse normal
			If 2 = MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Iif(ln#0,Left(lcResult,ln+1)+"...",lcResult),;
					Iif(goApp.EsModoPrg,1,0),"Retorno de "+lcClaseMet+" ("+lcSize+")")
			EndIf 
		EndIf
		
		*-- si especificó un resource, lo carga con el string retornado
		If This.IsOk and not IsNull(loRes)
			If not loRes.Load( lcResult)
				This.Err.SetFrom( loRes.Err)
			Else
				lcResult = .T.
			EndIf 
		EndIf

		*-- realiza log de llamada a métodos (si se especificó)
		If goApp.LogServices And Not Empty(lcExpCall)
			Local lcLogFile, lcAlias, lnPos1, lnPos2, lcTagName, lcCurArea, llIndexar
			lcCurArea = Select()
			lcLogFile = 'logservices.dbf'
			lcAlias = JustStem(lcLogFile)
			lcTagName = Left(lcAlias,10)
			
			If Not File(lcLogFile)
				Select 0
				Create Table (lcLogFile) (ModDesde C(3), ModHasta C(3), Descrip C(30), Componente C(30), Servicio C(30) ) 
				Index On Alltrim(ModHasta)+Alltrim(Componente)+Alltrim(Servicio) Tag (lcTagName)
			Else
				If Not Used(lcAlias)
					USE (lcLogFile) Alias (lcAlias) In 0 Shared
				EndIf 
			EndIf 
			
			Select(lcAlias)
			
			llIndexar = Iif( Not File( JustStem(lcLogFile)+'.cdx' ), .T., Iif(Lower(Tag(JustStem(lcLogFile)+'.cdx', 1)) # Lower(lcTagName), .T., .F.))
			If llIndexar
				Index On Alltrim(ModHasta)+Alltrim(Componente)+Alltrim(Servicio) Tag (lcTagName)
			EndIf 
			
			lcSistEmul = Iif(Empty(This.Sistema),goApp.MasterId, Upper(This.Sistema))
			lcClaseEmul = This.ClaseEnt
			
			lnPos1 = At('.', lcExpCall) + 1
			lnPos2 = At('(', lcExpCall) - lnPos1
			
			If Not Seek( Alltrim(lcSistEmul)+Alltrim(lcClaseEmul)+Alltrim( Substr( lcExpCall, lnPos1, lnPos2 )), Substr(lcLogFile,1,At('.',lcLogFile)-1), lcTagName)
				Insert into (lcAlias) (ModDesde, ModHasta, Componente, Servicio) ;
					Values (goApp.MasterId, lcSistEmul, lcClaseEmul, Substr( lcExpCall, lnPos1, lnPos2 ))
			EndIf 
			
			If Used(lcAlias)
				USE in (lcAlias)
			EndIf 
			
			If not Empty(lcCurArea)
				Select (lcCurArea)
			EndIf 
		EndIf 

		*-- retorna
		goApp.TerminarCrono( loCrono)
		loMouse = Null   && restablece mouse normal
		Return Iif(This.IsOk, lcResult, NULL)
	EndFunc
	
	*===================================================================
	Function InvocarNet( lvRes, lcMetodo, lnCantPar, lvP1,lvP2,lvP3,lvP4,lvP5,lvP6,lvP7,lvP8,lvP9,lvP10,lvP11,lvP12,lvP13,lvP14,lvP15,lvP16,lvP17,lvP18,lvP19,lvP20)
		* Realiza la invocacion a un componente NET
		* [JMarcenaro/Sgc4] Se agrega este método
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lcExpCall, lcReqFormats, loRes, lcRetType, lcHost
		Local loEntidad, lcXmlErr, lcResult, loErr, lcTerminal, lcFile
		Local lcOnErr, llModoPrg, loCrono, lcClaseMet, lnLen, lcSize
		Local lcSistEmul, lcClaseEmul, lcMetodoEmul, lcRetEmul, lc, laVec(1)
		Local loMouse, loProxy
		
		*-- preparacion
		Do case
		Case Vartype(lvRes)='O'
			lcRetType = 'Res'
			lcReqFormats = "DS.ADO"
			loRes = lvRes
		Case Vartype(lvRes)='C'
			If Left(lvRes,4) == 'XML:'
				lcRetType = 'Xml'
				lcReqFormats = Substr(lvRes,5)
			Else
				lcRetType = 'Res'
				lcReqFormats = lvRes
			EndIf 
			loRes = null
		Otherwise 
			lcRetType = 'Str'
			lcReqFormats = ""
			loRes = null
		EndCase 
		lcTerminal = Left(Sys(0),Rat(" # ",Sys(0))-1)
		lcClaseMet = This.ClaseEnt+"."+lcMetodo

		*-- verifica si hay emulación
		lcSistEmul = Iif(Empty(This.Sistema),goApp.MasterId, Upper(This.Sistema))
		lcClaseEmul = This.ClaseEnt
		lcMetodoEmul = lcMetodo
		lcRetEmul = goApp.PxyMgr.VerificarEmul(@lcSistEmul, @lcClaseEmul, @lcMetodoEmul)
		If not goApp.PxyMgr.IsOk
			This.Err.SetFrom( goApp.PxyMgr.Err)
		EndIf 

		*-- verifica si quiere debugging del XML enviado
		If This.IsOk and vartype(lvP1)="C" and Left(lvP1,2)="<?";
				and (goApp.DebugXmlParam = '*' or Atc(lcClaseMet,goApp.DebugXmlParam) > 0)

			*-- graba a file y lo informa en pantalla 
			lcFile = "Temp\Param_"+Strtran(lcClaseMet,".","_")+".xml"
			StrToFile( lvP1, lcFile)
			ln = At(Chr(13),lvP1,14)
			MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Iif(ln#0,Left(lvP1,ln+1)+"...",lvP1),;
					0,"Parametro XML de "+lcClaseMet)
		EndIf
		
		*-- verifica tipo de formato a solicitar para cargar el resource
		loMouse = CreateObject("MouseWait")  && establece mouse de espera
		loCrono = goApp.IniciarCrono("Pxy.Invocar", lcClaseMet)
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
		EndIf

		If This.IsOk and IsNull(goApp.oBridge)		
			goApp.GetNetBridge(this.Err)
		EndIf

		*-- arma expresion para invocar
		If This.IsOk and IsNull(lcRetEmul)
			lcHost = Iif(IsNull(this.Host) or Empty(this.Host), "localhost", this.Host) 
			
			dimension laPar[6+lnCantPar]
			laPar[1] = lcReqFormats
			laPar[2] = lcHost
			laPar[3] = lcSistEmul
			laPar[4] = lcClaseEmul
			laPar[5] = lcMetodoEmul
			laPar[6] = lcTerminal

			For ln=1 to lnCantPar
				lc = "lvP"+tran(ln)
				*-- si el param. viene envuelto en un ParamInfo, extrae su valor
				If Type(lc)="O"
					lvValue = Evaluate(lc)
					If AClass("laVec", lvValue) >= 2 AND Upper(laVec(1))="PARAMINFO"
						Store lvValue.Value to (lc)
					Else
						This.Err.SetNew(-1,"Parámetros de tipo objeto no implementados")
						Exit
					EndIf 
				EndIf 
				laPar[6+ln] = Evaluate(lc)
			Next
			lcExpCall = "goApp.oBridge.InvokeMethod_ParameterArray(goApp.oNetProxy,'Invocar" + lcRetType + "',@laPar)"
		EndIf 


		*-- invoca al método de la clase que corresponda, recupera info error
		If This.IsOk 
			If not IsNull(lcRetEmul)  && retorno del emulador
				lcResult = lcRetEmul
			Else
				Doevents 
				lcXmlErr = ""
				lcOnErr = On("Error")
				*--  invoca
				PRIVATE  pnCantErr, paVecErr
				Dimension paVecErr[1,7]
				pnCantErr = 0
				If llModoPrg && DLL en modo PRG => cancelar si error!
					On Error
				Else
					On ERROR pnCantErr = AError(paVecErr)
				EndIf 
*!*					If MessageBox(lcSistEmul+"."+lcClaseEmul+"."+lcMetodoEmul+"  ("+Transform(lnCantPar)+" param.)",64+1,"Va a invocar") != 1
*!*						Set Step On 
*!*						suspend
*!*					EndIf 

				lcResult = &lcExpCall
				
*!*					If not IsNull(lcResult) and Asc(lcResult) <> 255
*!*						MessageBox(lcResult, 64, "Retorno Ok")
*!*					EndIf 
				
				Doevents
				On ERROR &lcOnErr
				loEntidad = Null   && no invocar a Release!!! porque es stateless
				goApp.RegistrarCrono( loCrono, "Retorno de método NET")
				*-- run-time error en la ejecución
				If pnCantErr > 0
					DO case
					Case llModoPrg
						This.Err.SetNew( paVecErr[1,1],paVecErr[1,2],paVecErr[1,3],;
							This.ClaseEnt+"."+lcMetodo)
					Case paVecErr[1,1] = 1426 and Left(Nvl(paVecErr[1,3],"???"),8)="80070005"
						This.Err.SetNew( , "No puede instanciarse el objeto - Verifique permisos",;
							Iif(Empty(This.Sistema),"","("+This.Sistema+") ")+This.ClaseEnt)
					Otherwise 
						This.Err.SetNew( Nvl(paVecErr[1,7],-1),Iif(Empty(paVecErr[1,3]),Transform(paVecErr[1,2]),paVecErr[1,3]),paVecErr[1,4],;
							This.ClaseEnt+"."+lcMetodo)
					EndCase
				EndIf 
			EndIf 
		EndIf 
		loEntidad = Null   && no invocar a Release!!! porque es stateless
				
		If This.IsOk 
			*-- recupera info error
			Do Case
				Case IsNull(lcResult)
					This.Err.SetNew( , "Retorno nulo de invocación")
					
				*-- error retornado en lcResult (XML)
				Case Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
					With CreateObject("CGenXml")
						loErr = .XmlToObject(Substr(lcResult,2), CreateObject("Err"))
						If .lError
							This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
						Else
							loErr.Msg = Strtran(loErr.Msg,"[#1]","Intente nuevamente.")
							This.Err.SetFrom( loErr, loErr.Value)
						EndIf
					EndWith  
*!*						MessageBox("Error " +Str(loErr.Value)+Chr(13)+loErr.Msg,48,"Error en "+lcClaseEmul+"."+lcMetodoEmul)

				*-- resultado zipeado
				Case Asc(lcResult) = 254    && chr(254) indica que viene comprimido
					lnLen = Len(lcResult)
					With CreateObject("CRes")
						lcResult = .Uncompress( lcResult)
						If .Err.Value # 0
							This.Err.SetFrom( .Err)
						EndIf 
					EndWith
			EndCase 
		EndIf
		
		*-- verifica si quiere debugging del retorno de proxy
		If This.IsOk and (goApp.DebugPxyReturn = '*' or Atc(lcClaseMet,goApp.DebugPxyReturn) > 0)
			*-- graba a file, muestra en pantalla y da opción de suspender
			lcFile = "Temp\Return_"+Strtran(lcClaseMet,".","_")+".xml"
			StrToFile( lcResult, lcFile)
			lcSize = Transform(Len(lcResult))+" bytes"
			If not Empty(lnLen)
				lcSize = lcSize+", viajaron "+Transform(lnLen)
			EndIf 
			ln = At(Chr(13),lcResult,14)
			loMouse = Null   && restablece mouse normal
			If 2 = MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Iif(ln#0,Left(lcResult,ln+1)+"...",lcResult),;
					Iif(goApp.EsModoPrg,1,0),"Retorno de "+lcClaseMet+" ("+lcSize+")")
			EndIf 
		EndIf
		
		*-- si especificó un resource, lo carga con el string retornado
		If This.IsOk and not IsNull(loRes)
			If not loRes.Load( lcResult)
				This.Err.SetFrom( loRes.Err)
			Else
				lcResult = .T.
			EndIf 
		EndIf

		*-- realiza log de llamada a métodos (si se especificó)
		If goApp.LogServices And Not Empty(lcExpCall)
			Local lcLogFile, lcAlias, lnPos1, lnPos2, lcTagName, lcCurArea, llIndexar
			lcCurArea = Select()
			lcLogFile = 'logservices.dbf'
			lcAlias = JustStem(lcLogFile)
			lcTagName = Left(lcAlias,10)
			
			If Not File(lcLogFile)
				Create Table (lcLogFile) (ModDesde C(3), ModHasta C(3), Descrip C(30), Componente C(30), Servicio C(30) ) 
				USE (lcLogFile) Alias (lcAlias) In 0 Shared 
				Index On Alltrim(ModHasta)+Alltrim(Componente)+Alltrim(Servicio) Tag (lcTagName)
			Else
				If Not Used(lcAlias)
					USE (lcLogFile) Alias (lcAlias) In 0 Shared
				EndIf 
			EndIf 
			
			Select(lcAlias)
			
			llIndexar = Iif( Not File( JustStem(lcLogFile)+'.cdx' ), .T., Iif(Lower(Tag(JustStem(lcLogFile)+'.cdx', 1)) # Lower(lcTagName), .T., .F.))
			If llIndexar
				Index On Alltrim(ModHasta)+Alltrim(Componente)+Alltrim(Servicio) Tag (lcTagName)
			EndIf 
			
			lcSistEmul = Iif(Empty(This.Sistema),goApp.MasterId, Upper(This.Sistema))
			lcClaseEmul = This.ClaseEnt
			
			lnPos1 = At('.', lcExpCall) + 1
			lnPos2 = At('(', lcExpCall) - lnPos1
			
			If Not Seek( Alltrim(lcSistEmul)+Alltrim(lcClaseEmul)+Alltrim( Substr( lcExpCall, lnPos1, lnPos2 )), Substr(lcLogFile,1,At('.',lcLogFile)-1), lcTagName)
				Insert into (lcAlias) (ModDesde, ModHasta, Componente, Servicio) ;
					Values (goApp.MasterId, lcSistEmul, lcClaseEmul, Substr( lcExpCall, lnPos1, lnPos2 ))
			EndIf 
			
			If Used(lcAlias)
				USE in (lcAlias)
			EndIf 
			
			If not Empty(lcCurArea)
				Select (lcCurArea)
			EndIf 
		EndIf 

		*-- retorna
		goApp.TerminarCrono( loCrono)
		loMouse = Null   && restablece mouse normal
		Return Iif(This.IsOk, lcResult, NULL)
	EndFunc
	
	*===================================================================
	Function InvocarSvc( lvRes, lcMetodo, lnCantPar, lvP1)
		* Realiza la invocacion a un servicio SGC.NET
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc, lc2, i, loRes, lcResult, lcReqFormat, lcFile, lcMessage, lnRetCode, lcAlias
		Local loCrono, loMouse
		Local lcTerminal, laVec(1)
		Local lcSvcUrl, lcNspc
		Local loSOAP
		Local loRoot As MSXML2.IXMLDOMDocument2
		Local loDoc As MSXML2.IXMLDOMDocument2
		Local loXmlRet As MSXML2.IXMLDOMNode
		Local loNode As MSXML2.IXMLDOMNode
*GL*			Local loNode2 As MSXML2.IXMLDOMNode
*GL*			Local loTable As MSXML2.IXMLDOMNode
*GL*			Local loRows As MSXML2.IXMLDOMNodeList
		Local loIP
		Local lcType, lvValue
		
		*-- preparacion
		loMouse = CreateObject("MouseWait")  && establece mouse de espera
		loCrono = goApp.IniciarCrono("Pxy.Invocar", Trim(This.SvcName)+"."+lcMetodo)
		
		If Vartype(lvRes)='O'
			If Not lvRes.HasTablesStruct()
				lcReqFormat = 'DS.ADO'  && datos y estructura en formato ADO
			Else
				lcReqFormat = '*'  && cualquier formato
			EndIf
		EndIf
		
		If This.IsOk 
			* -- inicia armado del request (XML)
			loSOAP = CREATEOBJECT("wwSOAP")
			loDoc = CREATEOBJECT("MSXML2.DomDocument")
			lcNspc = 'http://cencosud.com.ar/VfpDispatcherRequest.xsd'
			
			loRoot = loDoc.appendChild(loDoc.createNode(1,"VfpDispatcherRequest", lcNspc))
			
			loNode = loRoot.appendChild( loDoc.createNode(1,"ServiceName", lcNspc))
			loNode.text = This.SvcName

			loNode = loRoot.appendChild(loDoc.createNode(1,"OperationName", lcNspc))
			loNode.text = lcMetodo

			loNode = loRoot.appendChild(loDoc.createNode(1,"SvcToken", lcNspc))
			loIP = CREATE("wwIPStuff")
			lcTerminal = Left(Sys(0),Rat(" # ",Sys(0))-1)
			lc = goApp.Usuario+Chr(0)+lcTerminal
			lc2 = ""
			For i = 1 to Len(lc)
				lc2 = lc2 + Chr(254 - Asc(Substr(lc, i, 1)))
			EndFor
			loNode.text = loIP.Base64Encode(lc2)
			loIP = null

			loNode = loRoot.appendChild( loDoc.createNode(1,"ReqFormat", lcNspc))
			loNode.text = lcReqFormat

			loNode = loRoot.appendChild(loDoc.createNode(1,"Parameter", lcNspc))
			If lnCantPar = 1
				* -- procesa el parametro agregándolo al request
				If Vartype(lvP1) = "O"
					*-- Controla si el parametro es de tipo XMLDOM
					If Type("lvP1.NodeType") = "N" 
						loNode.appendChild(lvP1)
					Else
						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
					EndIf
				Else
					This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
				EndIf
			EndIf
		EndIf
		
		* -- obtiene def. del servicio
		If This.IsOk
			lcSvcUrl = This.SvcUrl + "?WSDL"
			loSOAP.ParseServiceWSDL(lcSvcUrl)
			If loSOAP.lError
			   This.Err.SetNew(-1,loSoap.cErrorMsg)
			EndIf 
		EndIf
		
		* -- realiza la invocacion
		If This.IsOk 
			loSOAP.AddParameter("xmlReq",loRoot)
			loXmlRet = loSOAP.CallWSDLMethod("Execute")
			loSoap.oHttp = null
			loSoap.oSDL = null
			loSoap.oWSDLMethod = null
			If loSOAP.lError
			   This.Err.SetNew(-1,"Error al conectarse con el servicio: "+loSoap.cErrorMsg)
			EndIf 
		EndIf
		
		*-- verifica si quiere debugging del retorno de proxy
		If This.IsOk and (goApp.DebugPxyReturn = '*' or goApp.DebugPxyReturn = This.SvcName)
			*-- graba a file, muestra en pantalla y da opción de suspender
			lcFile = "Temp\Return_"+Strtran(This.SvcName,".","_")+".xml"
			StrToFile( loXmlRet.xml, lcFile)
			loMouse = Null   && restablece mouse normal
			MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Left(loXmlRet.xml,500), 0,;
					"Retorno de "+This.SvcName)
		EndIf
		
		* -- analiza el response (codigo y mensaje de error)
		If This.IsOk 
			loNode = loXmlRet.childNodes[0].selectSingleNode("ReturnCode")
			lnRetCode = Iif(loNode=null,0,Val(loNode.text))
			If lnRetCode # 0 then
				loNode = loXmlRet.childNodes[0].selectSingleNode("Message")
				lcMessage = Iif(loNode=null,"",loNode.text)
				This.Err.SetNew(lnRetCode,lcMessage)
			EndIf 
		EndIf 
		
		* -- analiza los datos retornados (retorno Ok)
		If This.IsOk 
			loNode = loXmlRet.firstChild.selectSingleNode("Data")
			If (IsNull(loNode))
				This.Err.SetNew(-1,"Falta elemento <Data> en el XML retornado.")
			EndIf
		EndIf
		
		If This.IsOk 
			If Vartype(lvRes)#"O" 
				* -- retornar string con los datos, sin volcarlos al resource recibido
				loRes = null
				lcResult = Iif(loNode.hasChildNodes(),loNode.firstChild.xml,loNode.text)
			Else
				* -- volcar los datos a un resource
				loRes = lvRes
				lcResult = ""
				
*GL*					If not IsNull(loNode.firstChild);
*GL*								and not IsNull(loNode.firstChild.firstChild);
*GL*								and loNode.firstChild.firstChild.nodeName = "_Schema"
*GL*								
*GL*						loNode2 = loNode.firstChild.firstChild && "<_Schema>"
*GL*						loNode.firstChild.removeChild( loNode2)
*GL*						
*GL*						loXml = CreateObject("wwXml")
*GL*						For Each loTable in loNode2.childNodes
*GL*							lcAlias = loTable.attributes.getNamedItem("name").text
*GL*							lc = loTable.text
*GL*							If Used(lcAlias)
*GL*								USE in lcAlias
*GL*							EndIf
*GL*							Create Cursor (lcAlias) (&lc.)
*GL*							If not loRes.IsTable(lcAlias)
*GL*								loRes.AddCursor( lcAlias, lcAlias)
*GL*							EndIf 
*GL*							Select (lcAlias)
*GL*							If loRes.EnableBuffering
*GL*								CursorSetProp("Buffering",5)
*GL*							EndIf 
*GL*							If loNode.firstChild.hasChildNodes()
*GL*								If loNode2.childNodes.length = 1 && una sola tabla
*GL*									loRows = loNode.firstChild.childNodes
*GL*								Else 
*GL*									loRows = loNode.firstChild.selectNodes(lcAlias)
*GL*								EndIf 
*GL*								If loRows.length > 0
*GL*									loXml.ParseXmlToCursor(loRows,.t.)
*GL*								EndIf 
*GL*							EndIf 
*GL*							Go top
*GL*						EndFor
*GL*						loXml = null
*GL*					Else
					If loRes.HasTablesStruct()
						loRes.CreateFromStruct()
						lcAlias = loRes.GetAlias(0)
						Select (lcAlias)
						XMLToCursor(loNode.firstChild.xml, lcAlias)
					Else
						This.Err.SetNew(-1, "No puede procesar retorno sin la estructura de cursores")
					EndIf
*GL*					EndIf
			EndIf
		EndIf
		
		*-- retorna
		goApp.TerminarCrono(loCrono)
		loMouse = Null   && restablece mouse normal
		loXmlRet = Null
		loNode = Null
		loDoc = Null
		loRoot = Null
		loSOAP = Null
*GL*			loRows = Null
*GL*			loTable = Null
*GL*			loNode2 = Null
		
		Return Iif(This.IsOk, lcResult, Null)
	EndFunc
	
	*===================================================================
	Function InvocarWebSvc( lvRes, lcMetodo, lnCantPar, lvP1)
		* Realiza la invocacion a un servicio .NET
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loCrono, loMouse, loSB, loHTTP, loReturn, loReturnNode, loNode, loRes, loBody
		Local lcEnvelope, lcReturnEnvelope, lcEnvelopeNodeName, lcBodyNodeName, lcReturn
		Local lcFirstChildBaseName, lcFirstChildPrefix, lcErrorSOAP, lcErrorCodeSOAP
		Local lcFile, lcAlias
		Local lnIndex
		
		*-- preparacion
		loMouse = CreateObject("MouseWait")  && establece mouse de espera
		loCrono = goApp.IniciarCrono("Pxy.Invocar", Trim(This.SvcName)+"."+lcMetodo)
		
		* -- procesa el parametro agregándolo al request
		If lnCantPar = 1
			If Vartype(lvP1) = "O"
				*-- Controla si el parametro es de tipo XMLDOM
				If Type("lvP1.NodeType") <> "N" 
					This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
				EndIf
			Else
				This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
			EndIf
		EndIf
		
		If This.IsOk
			*-- Create the SOAP Envelope
			loSB = CreateObject("cStringBuilder")
			loSB.Append("<?xml version='1.0' encoding='utf-8'?>")
			loSB.Append("<soap:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/'>")
			loSB.Append("<soap:Body>")
			If lnCantPar = 1			
				loSB.Append(lvP1.xml)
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
			This.Err.Do("lvP1.open('POST', lvP2, .F.)", loHTTP, This.SvcUrl)
		EndIf
		
		If This.IsOk
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('Content-Type', 'text/xml; charset=utf-8')", loHTTP)
		EndIf
		
		If This.IsOk And Not IsNull(lcMetodo) And Not Empty(lcMetodo)
	    	*-- Set a standard SOAP/XML header for the content-type
			This.Err.Do("lvP1.setRequestHeader('SOAPAction', lvP2)", loHTTP, lcMetodo)
		EndIf
		
		If This.IsOk
			*-- Make the SOAP call
			This.Err.Do("lvP1.send(lvP2)", loHTTP, lcEnvelope)
		EndIf
		
		If This.IsOk
			*-- Get the return envelope
			lcReturnEnvelope = This.Err.Eval("lvP1.responseText", loHTTP)
			If This.IsOk And Not "http://schemas.xmlsoap.org/soap/envelope/" $ lcReturnEnvelope
				This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl)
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
					loReturnNode = This.Err.Eval("lvP1.selectSingleNode('" + lcEnvelopeNodeName + "/" + lcBodyNodeName + "').firstChild", loReturn)
				EndIf
				
				If This.IsOk
					lcReturn = This.Err.Eval("lvP1.xml", loReturnNode)
				EndIf
				
				If This.IsOk
					*-- Check Errors
					lcFirstChildBaseName = loBody.firstChild.baseName
					lcFirstChildPrefix = loBody.firstChild.prefix
					If lcFirstChildBaseName == "Fault"
						lcErrorSOAP = This.Err.Eval("lvP1.selectSingleNode('//faultstring').text", loReturn)
						If This.IsOk And Not Empty(lcErrorSOAP)
							This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
						Else
							This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl)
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
											This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl)
										Else
											lcErrorSOAP = loNode.text
											This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
										EndIf
									Else
										lcErrorSOAP = loNode.text
										This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl + Chr(13) + Chr(10) + lcErrorSOAP)
									EndIf
								EndIf
							EndIf
						EndIf
					EndIf
				Else
					This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl)
				EndIf
			Else
				This.Err.SetNew(-1, "Error al invocar WebService: " + This.SvcUrl)
			EndIf
		EndIf
		
		*-- verifica si quiere debugging del retorno de proxy
		If This.IsOk and (goApp.DebugPxyReturn = '*' or goApp.DebugPxyReturn = This.SvcUrl)
			*-- graba a file, muestra en pantalla y da opción de suspender
			lcFile = "Temp\Return_"+Strtran(This.SvcName,".","_")+".xml"
			StrToFile( loReturnNode.xml, lcFile)
			loMouse = Null   && restablece mouse normal
			MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
					+Left(loReturnNode.xml,500), 0,;
					"Retorno de "+This.SvcName)
		EndIf
		
		If This.IsOk
			If Vartype(lvRes)="O"
				* -- volcar los datos a un resource
				loRes = lvRes
				lcReturn = ""
				
				If loRes.HasTablesStruct()
					loRes.CreateFromStruct()
					lcAlias = loRes.GetAlias(0)
					Select (lcAlias)
					XMLToCursor(loReturnNode.firstChild.xml, lcAlias)
				Else
					This.Err.SetNew(-1, "No puede procesar retorno sin la estructura de cursores")
				EndIf
			EndIf
		EndIf
		
		*-- retorna
		goApp.TerminarCrono(loCrono)
		loCrono = Null
		loMouse = Null   && restablece mouse normal
		loRes = Null
		loNode = Null
		loReturnNode = Null
		loReturn = Null
		loHTTP = Null
		
		Return Iif(This.IsOk, lcReturn, Null)
	EndFunc

*GL*		*===================================================================
*GL*		Function InvocarWebSvc( lvRes, lcMetodo, lnCantPar, lvP1)
*GL*			* Realiza la invocacion a un servicio .NET
*GL*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*GL*			Local lc, lc2, i, loRes, lcResult, lcFile, lcMessage, lnRetCode , lcAlias
*GL*			Local loCrono, loMouse
*GL*			Local lcSvcUrl
*GL*			Local loSOAP
*GL*			Local loXmlRet As MSXML2.IXMLDOMNode
*GL*			Local loNode As MSXML2.IXMLDOMNode
*GL*	*GL*			Local loNode2 As MSXML2.IXMLDOMNode
*GL*	*GL*			Local loTable As MSXML2.IXMLDOMNode
*GL*	*GL*			Local loRows As MSXML2.IXMLDOMNodeList
*GL*			
*GL*			*-- preparacion
*GL*			loMouse = CreateObject("MouseWait")  && establece mouse de espera
*GL*			loCrono = goApp.IniciarCrono("Pxy.Invocar", Trim(This.SvcName)+"."+lcMetodo)
*GL*			
*GL*			* -- procesa el parametro agregándolo al request
*GL*			If lnCantPar = 1
*GL*				If Vartype(lvP1) = "O"
*GL*					*-- Controla si el parametro es de tipo XMLDOM
*GL*					If Type("lvP1.NodeType") <> "N" 
*GL*						This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*					EndIf
*GL*				Else
*GL*					This.Err.SetNew(-1, "Tipo de dato del Request no implementado.")
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			* -- obtiene def. del servicio
*GL*			If This.IsOk
*GL*				loSOAP = CreateObject("wwSOAP")
*GL*				lcSvcUrl = This.SvcUrl + "?WSDL"
*GL*				loSOAP.ParseServiceWSDL(lcSvcUrl)
*GL*				If loSOAP.lError
*GL*				   This.Err.SetNew(-1,loSoap.cErrorMsg)
*GL*				EndIf 
*GL*			EndIf
*GL*			
*GL*			* -- realiza la invocacion
*GL*			If This.IsOk 
*GL*				If lnCantPar = 1
*GL*					loSOAP.AddParameter("xmlReq",lvP1)
*GL*				EndIf
*GL*				loXmlRet = loSOAP.CallWSDLMethod(lcMetodo)
*GL*				loSoap.oHttp = null
*GL*				loSoap.oSDL = null
*GL*				loSoap.oWSDLMethod = null
*GL*				If loSOAP.lError
*GL*				   This.Err.SetNew(-1,"Error al conectarse con el servicio: "+loSoap.cErrorMsg)
*GL*				EndIf 
*GL*			EndIf
*GL*			
*GL*			*-- verifica si quiere debugging del retorno de proxy
*GL*			If This.IsOk and (goApp.DebugPxyReturn = '*' or goApp.DebugPxyReturn = This.SvcUrl)
*GL*				*-- graba a file, muestra en pantalla y da opción de suspender
*GL*				lcFile = "Temp\Return_"+Strtran(This.SvcName,".","_")+".xml"
*GL*				StrToFile( loXmlRet.xml, lcFile)
*GL*				loMouse = Null   && restablece mouse normal
*GL*				MessageBox("Grabado en "+lcFile+Chr(13)+Chr(13);
*GL*						+Left(loXmlRet.xml,500), 0,;
*GL*						"Retorno de "+This.SvcName)
*GL*			EndIf
*GL*			
*GL*			If This.IsOk
*GL*				loNode = loXmlRet
*GL*				If Vartype(lvRes)#"O"
*GL*					* -- retornar string con los datos, sin volcarlos al resource recibido
*GL*					loRes = null
*GL*					lcResult = Iif(loNode.hasChildNodes(),loNode.firstChild.xml,loNode.text)
*GL*				Else
*GL*					* -- volcar los datos a un resource
*GL*					loRes = lvRes
*GL*					lcResult = ""
*GL*					
*GL*	*GL*					If not IsNull(loNode.firstChild);
*GL*	*GL*								and not IsNull(loNode.firstChild.firstChild);
*GL*	*GL*								and loNode.firstChild.firstChild.nodeName = "_Schema"
*GL*	*GL*								
*GL*	*GL*						loNode2 = loNode.firstChild.firstChild && "<_Schema>"
*GL*	*GL*						loNode.firstChild.removeChild( loNode2)
*GL*	*GL*						
*GL*	*GL*						loXml = CreateObject("wwXml")
*GL*	*GL*						For Each loTable in loNode2.childNodes
*GL*	*GL*							lcAlias = loTable.attributes.getNamedItem("name").text
*GL*	*GL*							lc = loTable.text
*GL*	*GL*							If Used(lcAlias)
*GL*	*GL*								USE in lcAlias
*GL*	*GL*							EndIf
*GL*	*GL*							Create Cursor (lcAlias) (&lc.)
*GL*	*GL*							If not loRes.IsTable(lcAlias)
*GL*	*GL*								loRes.AddCursor( lcAlias, lcAlias)
*GL*	*GL*							EndIf 
*GL*	*GL*							Select (lcAlias)
*GL*	*GL*							If loRes.EnableBuffering
*GL*	*GL*								CursorSetProp("Buffering",5)
*GL*	*GL*							EndIf 
*GL*	*GL*							If loNode.firstChild.hasChildNodes()
*GL*	*GL*								If loNode2.childNodes.length = 1 && una sola tabla
*GL*	*GL*									loRows = loNode.firstChild.childNodes
*GL*	*GL*								Else 
*GL*	*GL*									loRows = loNode.firstChild.selectNodes(lcAlias)
*GL*	*GL*								EndIf 
*GL*	*GL*								If loRows.length > 0
*GL*	*GL*									loXml.ParseXmlToCursor(loRows,.t.)
*GL*	*GL*								EndIf 
*GL*	*GL*							EndIf 
*GL*	*GL*							Go top
*GL*	*GL*						EndFor
*GL*	*GL*						loXml = null
*GL*	*GL*					Else
*GL*						If loRes.HasTablesStruct()
*GL*							loRes.CreateFromStruct()
*GL*							lcAlias = loRes.GetAlias(0)
*GL*							Select (lcAlias)
*GL*							XMLToCursor(loNode.firstChild.xml, lcAlias)
*GL*						Else
*GL*							This.Err.SetNew(-1, "No puede procesar retorno sin la estructura de cursores")
*GL*						EndIf
*GL*	*GL*					EndIf
*GL*				EndIf
*GL*			EndIf
*GL*			
*GL*			*-- retorna
*GL*			goApp.TerminarCrono(loCrono)
*GL*			loMouse = Null   && restablece mouse normal
*GL*			loNode = Null
*GL*			loSOAP = Null
*GL*			loXmlRet = Null
*GL*			loNode = Null
*GL*	*GL*			loRows = Null
*GL*	*GL*			loTable = Null
*GL*	*GL*			loNode2 = Null
*GL*			
*GL*			Return Iif(This.IsOk, lcResult, Null)
*GL*		EndFunc
	
EndDefine 
*************************************************************************
* Clase wrapper para especificar el tipo en invocaciones a servicios .NET
*************************************************************************
Define Class ParamInfo as Custom
	Value = 0
	Type = ""
	Procedure Init(lvValue,lcType)
		this.Value = lvValue
		this.Type = lcType
	Endproc
EndDefine
