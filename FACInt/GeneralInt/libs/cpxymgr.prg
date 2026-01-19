* Clase: CPxyMgr
* Manager de Objetos Proxy 
* Se crea un solo objeto de esta clase (dentro de goApp) 
* en una sesion de datos propia, con las tablas necesarias
* para obtener Host y ClsId a partir de un ProgId
* Utiliza la clase auxiliar (definida aquí: CPxyAux) para que en modo PRG
* el objeto se instancie EN OTRA SESION DE DATOS

#Include "GeneralSha\Libs\Comun.H"

* Este CLSID es invariable (el proyecto se conserva en VSS con esa info)
#Define CLSID_CONFIGSG_AMBIENTE 	"{B6436144-1788-4293-B01E-EF17FE1959B1}"

do progs\main.prg   && para pruebas desarrollo

*************************************************************************
Define class CPxyMgr as CSession

	*-- valores leidos de configuracion de prueba
	ConfigSG_UsePrg = .f.
	* [JMarcenaro/Sgc4]				ConfigSG_Host = ""
	* [JMarcenaro/Sgc4] agregado desde acá
	ConfigSG_IsNet = .f.
	* hasta acá
	MasterBiz_UsePrg = .f.
	* [JMarcenaro/Sgc4]				MasterBiz_Host = ""
	
	*-- datos XML del emulador
	XmlEmulDat = null
		
	*===================================================================
	Procedure Prepare( loApp, loXmlDom)
		* Tareas de preparacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lc, loNode, lcPath, loAmbiente, lcResult, loRes, lcClsId, lcHost, loBridge, llMasterAsignado

		*-- preparación	
		This.Err.Reset
		llMasterAsignado = .F.  && [JMarcenaro/Sgc4]  
		* configuracion de servers: app -> host
		Create Cursor ConfigServers (ServerType C(5),Id C(60),Host C(50))
		Index On Upper(ServerType+Id) tag TypeId
		* cursor auxiliar, de trabajo
		Create Cursor WkServers     (ServerType C(5),Id C(60),Host C(50))
		* configuracion de clases: ProgId -> ClsId
		Create Cursor ConfigClases  (AppId C(10),Class C(60),ProgId C(64),ClsId C(38),Active C(1))
		Index On Upper(AppId+Class) tag AppId
		* otro cursor igual para listas en el objeto Biz (InvocarOtraApp)
		Create Cursor ConfigClases2 (AppId C(10),Class C(60),ProgId C(64),ClsId C(38),Active C(1))
		Index On Upper(AppId+Class) tag AppId
		* emulador
		Create Cursor Emulador (Clave C(60),TipoEmul C(1),Valor C(100))
		Index On Upper(Clave) Tag Clave
		If Empty(loApp.MasterId)
			This.Err.SetNew(,"Falta definir app 'master' en las referencias (XML)")
		EndIf 
		*-- lee configuracion de prueba
		If This.IsOk and Not IsNull(loXmlDom)
			loRes = CreateObject("CRes")
			With loRes
				*-- carga tabla y nodos XML
				.SetTableDef( "ServersOverride", , ,"ConfigServers")
				.Load(loXmlDom)
				If .Err.Value # 0 
					This.Err.SetFrom( .Err)
				Else
					*-- asigna props segun nodo ConfigSG
					If loApp.EsModoPrg
						loNode = .Doc.selectSingleNode("Root/ConfigSG/UsePrg")
						This.ConfigSG_UsePrg = Not IsNull(loNode) and loNode.text = 'Y'
					EndIf 
					loNode = .Doc.selectSingleNode("Root/ConfigSG/Host")
					* [JMarcenaro/Sgc4] se reemplaza esto
					* This.ConfigSG_Host = Iif(IsNull(loNode), "", loNode.text)
					* por esto:
					If not This.ConfigSG_UsePrg
						loApp.ConfigSG_Host = Iif(IsNull(loNode), "", ;
							Iif(loNode.text="(registry)", "", loNode.text))
						loNode = .Doc.selectSingleNode("Root/ConfigSG/HostType")
						This.ConfigSG_IsNet = Not IsNull(loNode) and loNode.text == 'net'
						loNode = .Doc.selectSingleNode("Root/ConfigSG/ClientGroup")
						loApp.ClientGroup = Iif(IsNull(loNode), "Default", loNode.text)
					EndIf 
					* hasta acá
					
					*-- asigna props segun nodo MasterBiz
					If loApp.EsModoPrg
						loNode = .Doc.selectSingleNode("Root/MasterBiz/UsePrg")
						This.MasterBiz_UsePrg = Not IsNull(loNode) and loNode.text = 'Y'
					EndIf 
					loNode = .Doc.selectSingleNode("Root/MasterBiz/Host")
					* [JMarcenaro/Sgc4] se reemplaza esto
					* This.MasterBiz_Host = Iif(IsNull(loNode), "", loNode.text)
					* [JMarcenaro/Sgc4] por esto:
					If Not This.MasterBiz_UsePrg
						loApp.MasterHost = Iif(IsNull(loNode), "", loNode.text)
						loNode = loXmlDom.documentElement.selectSingleNode("MasterBiz/HostType")
						llMasterAsignado = not IsNull(loNode)
						If Not Isnull(loNode) And loNode.Text = "net"
							loApp.MasterIsNet = .t.
						EndIf
					EndIf 
					* hasta acá
					
					loNode = Null
				EndIf 
			Endwith 
			loRes = loRes.Release()
		EndIf 
			
		*-- Si es modo PRG asigna paths adicionales
		If This.IsOk
			If This.MasterBiz_UsePrg
				Set PATH TO ("..\"+loApp.MasterName)
				do ("..\"+loApp.MasterName+"\Progs\SetLibs") with .T.  && evita Shared
			EndIf
		EndIf 
		
		*-- instancia al componente de configuracion general
		If This.IsOk
			loBridge = null     && [JMarcenaro/Sgc4] 
			If This.ConfigSG_UsePrg
				lcPath = Set("path",1)
				set path to ("..\ConfigSG;"+lcPath)
				do ("..\ConfigSG\Progs\SetProcs.Prg") with .T.
				set path to (lcPath)
				loAmbiente = createobject("Ambiente")
			Else 
				* [JMarcenaro/Sgc4] se reemplaza esto
*!*					lcClsId = CLSID_CONFIGSG_AMBIENTE
*!*					lcHost = This.ConfigSG_Host
*!*					loErr = CreateObject("Err")
*!*					loAmbiente = loErr.Eval("CreateObjectEx( '"+lcClsId+"','"+;
*!*						Iif(lcHost="(registry)","",lcHost)+"')")
*!*					If loErr.Value # 0
*!*	*GL*						This.Err.SetNew( , "Componente no registrado o distinto CLSID - "+lcHost;
*!*	*GL*							+Chr(13)+"ConfigSG.Ambiente, "+lcClsId)
*!*						This.Err.SetNew( , "Error al intentar instanciar el componente ConfigSG.Ambiente" ; 
*!*							+ Chr(13) + Chr(13) + "CLSID: " + lcClsId + Chr(13) + "Servidor: " + lcHost ;
*!*							+ Chr(13) + "Error: " +  loErr.Msg)
*!*					EndIf 
				* por esto:
				If This.ConfigSG_IsNet
					loBridge = loApp.GetNetBridge(this.Err)
				Else
					lcClsId = CLSID_CONFIGSG_AMBIENTE
					loErr = CreateObject("Err")
					loAmbiente = loErr.Eval("CreateObjectEx('" + lcClsId + "','" + loApp.ConfigSG_Host + "')")
					If loErr.Value # 0
	*GL*						This.Err.SetNew( , "Componente no registrado o distinto CLSID - "+lcHost;
	*GL*							+Chr(13)+"ConfigSG.Ambiente, "+lcClsId)
						This.Err.SetNew( , "Error al intentar instanciar el componente ConfigSG.Ambiente" ; 
							+ Chr(13) + Chr(13) + "CLSID: " + lcClsId + Chr(13) + "Servidor: " + loApp.ConfigSG_Host ;
							+ Chr(13) + "Error: " +  loErr.Msg)
					EndIf 
				EndIf 
				* hasta acá
				loErr = Null 
			EndIf 
		EndIf 
			
		*-- invoca al componente de configuracion general
		If This.IsOk
			* [JMarcenaro/Sgc4] se reemplaza esto
			* lcResult = loAmbiente.TraerConfigSG()
			* por esto:
			If IsNull(loBridge)
				lcResult = loAmbiente.TraerConfigSG()
			Else
				lcResult = loBridge.InvokeStaticMethod("Corp.Cencosud.Supermercados.Sgc4.SgcClient.Client", "TraerConfigSG")
			EndIf 
			* hasta acá
			If Asc(lcResult) = 255    && chr(255) indica que viene error a continuacion
				With CreateObject("CGenXml")
					loErr = .XmlToObject(Substr(lcResult,2), CreateObject("Err"))
					If .lError
						This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg+chr(13)+chr(10)+Substr(lcResult,2))
					Else
						This.Err.SetFrom( loErr, loErr.Value)
					EndIf
				EndWith  
			EndIf 
		EndIf 

		*-- carga info retornada por el configurador general
		If This.IsOk
			loRes = CreateObject("CRes")
			With loRes
				*-- completa cursor ConfigServers
				If Reccount("ConfigServers") = 0   && si no hay los carga directamente
					.SetTableDef( "Servers", , ,"ConfigServers")
				Else
					.SetTableDef( "Servers", , ,"WkServers")
				EndIf 
				.Load(lcResult)
				If .Err.Value # 0 
					This.Err.SetFrom( .Err)
				Else
					*-- si corresponde adiciona servers leidos de la configuracion gral.
					Select ConfigServers
					If Reccount("WkServers") > 0 
						*-- sólo adiciona los que no estén definidos..
						Select ww.* from WkServers ww;
							left join ConfigServers cc ;
								on ww.ServerType+ww.Id = cc.ServerType+cc.Id;
							having cc.Id is Null;
							into cursor WkServersNo
						Select ConfigServers
						Append from (Dbf("WkServersNo"))
						Use in WkServersNo
					EndIf 
					If not Seek(Upper("app  (default)"))
						This.Err.SetNew(, "Falta especificar aplicación '(default)' en la configuración")
					Else
						If not This.MasterBiz_UsePrg and not llMasterAsignado
							If this.GetAppOrDefault(loApp.MasterId, @lcHost)
								loApp.MasterIsNet = Left(lcHost,5) == "[net]"
								loApp.MasterHost = Iif(loApp.MasterIsNet, Trim(Substr(lcHost,6)), lcHost)							
							EndIf 
						EndIf 
					EndIf 
				EndIf 
			Endwith 
		EndIf 

		*-- lee info emulador
		If This.IsOk and File("Emulador.Xml")
			loRes = CreateObject("CRes")
			With loRes
				*-- carga tabla del XML
				.Load(FileToStr("Emulador.Xml"))
				If .Err.Value # 0 
					This.Err.SetFrom( .Err)
				EndIf 
			Endwith 
			loRes = loRes.Release()
		EndIf 

		*-- terminacion
		use in WkServers
		
		Return This.IsOk
	Endproc
	
	*===================================================================
	Function GetServer( lcServerType, lcId, lcHost)
		* Obtiene info del server correspondiente en ConfigServers,
		* la asigna a param. de output.
		* Retorna .T. si Ok, .F. (+info en Err) si no está definido
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		This.Err.Reset()

		*-- busca en el cursor
		If not Seek( Upper(Padr(lcServerType,5)+lcId), "ConfigServers")
			This.Err.SetNew( , "Servidor no definido en la configuración general", lcServerType+","+lcId)
			Return .f.
		EndIf 
		
		lcHost = Iif(Lower(Rtrim(ConfigServers.host))=="localhost",;
				"127.0.0.1", Rtrim(ConfigServers.host))
		Return .T.
	Endproc

	
	*===================================================================
	Function GetAppOrDefault( lcId, lcHost)
		* Obtiene info del server correspondiente en ConfigServers, considerando app default
		* la asigna a param. de output.
		* Retorna .T. si Ok, .F. (+info en Err) si no está definido
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		This.Err.Reset()

		*-- busca en el cursor
		If not Seek( Upper("app  "+lcId), "ConfigServers")
			*-- si no encuentra toma la aplicación default
			If not Seek( Upper("app  (default)"), "ConfigServers")
				This.Err.SetNew( , "No hay server app - (default) en la configuración general")
				Return .f.
			EndIf 		
		EndIf 
		
		lcHost = StrTran(Lower(Trim(ConfigServers.host)), "localhost", "127.0.0.1")
		Return .T.
	Endproc
	
	*===================================================================
	Function CreateObject( lcSistema, lcClaseEnt, llModoPrg)
		* Crea el objeto en forma remota (o como clase VFP, en desarrollo)
		* Obtiene Host y CLSID a partir de cursores de configuracion
		* El parámetro de SALIDA llModoPrg se asigna segun como se crea
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local llIsMaster, loEntidad, lcApp, lcClsId, lcHost, loSessionAux
		
		This.Err.Reset	
		llIsMaster = Empty(lcSistema) or Upper(lcSistema) = goApp.MasterId

		*-- selecciona modo de instanciacion
		llModoPrg = llIsMaster and This.MasterBiz_UsePrg
		If not llModoPrg

			*-- instanciar en modo COM
			lcApp = Iif(llIsMaster,goApp.MasterId,lcSistema)
			If This.IsOk and This.GetCallData(lcApp, lcClaseEnt, @lcHost, @lcClsId)
				If llIsMaster and not Empty(goApp.MasterHost)
					lcHost = goApp.MasterHost
				EndIf 
				loErr = CreateObject("Err")
				loEntidad = loErr.Eval("CreateObjectEx( '"+lcClsId+"','"+;
					Iif(lcHost="(registry)","",lcHost)+"')")
				If loErr.Value # 0
*GL*						This.Err.SetNew( , "Componente no registrado o distinto CLSID - "+lcHost;
*GL*							+Chr(13)+lcApp+"."+lcClaseEnt+", "+lcClsId)
					This.Err.SetNew( , "Error al intentar instanciar el componente " + lcApp + "." + lcClaseEnt ; 
						+ Chr(13) + Chr(13) + "CLSID: " + lcClsId + Chr(13) + "Servidor: " + lcHost ;
						+ Chr(13) + "Error: " +  loErr.Msg)
				EndIf 
				loErr = Null 
			EndIf 
			
		Else
			*-- instanciar en modo Prg (este sistema)
			loSessionAux = CreateObject("CPxyAux")
			loEntidad = loSessionAux.CreateObject( lcClaseEnt, goApp.MasterName)
			loSessionAux.Release
		EndIf
		
		Return Iif(This.IsOk, loEntidad, Null)
	EndFunc

	*===================================================================
	Function CreateObjectFromBiz( lcApp, lcClaseEnt)
		* Crea el objeto (DLL) en forma remota, 
		* invocado desde un modulo Biz que se ejecuta en modo PRG
		* Obtiene Host y CLSID a partir de cursores de configuracion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loEntidad, lcApp, lcClsId, lcHost
		
		This.Err.Reset	

		If This.GetCallData(lcApp, lcClaseEnt, @lcHost, @lcClsId, .T.)
			loErr = CreateObject("Err")
			loEntidad = loErr.Eval("CreateObjectEx( '"+lcClsId+"','"+;
				Iif(lcHost="(registry)","",lcHost)+"')")
			If loErr.Value # 0
*GL*					This.Err.SetNew( , "Componente no registrado o distinto CLSID - "+lcHost;
*GL*						+Chr(13)+lcApp+"."+lcClaseEnt+", "+lcClsId)
				This.Err.SetNew( , "Error al intentar instanciar el componente " + lcApp + "." + lcClaseEnt ; 
					+ Chr(13) + Chr(13) + "CLSID: " + lcClsId + Chr(13) + "Servidor: " + lcHost ;
					+ Chr(13) + "Error: " +  loErr.Msg)
			EndIf 
			loErr = Null 
		EndIf
		
		Return Iif(This.IsOk, loEntidad, Null)
	EndFunc

	*===================================================================
	Function VerificarEmul(lcSistEmul, lcClaseEmul, lcMetodoEmul)
		* Busca en la tabla Emulador si hay emulacion activa para ese comp/metodo
		* Asigna info en Err si hay error; en caso contrario retorna:
		*     Null si debe invocarse al componente indicado por los parametros
		*          (se pasan por referencia y pueden ser modificados acá)
		*     Un string (XML o no) si ese es el retorno a tener en cuenta.
		*          (NOTA: ese retorno puede ser info de "emulacion de error")
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcSisClaMet, loErr, ln1, ln2

		*-- realiza la busqueda, cancela si no hay emulacion
		This.Err.Reset
		lcSisClaMet = Upper(lcSistEmul)+"_"+lcClaseEmul+"_"+lcMetodoEmul
		If not Seek( Upper(lcSisClaMet), "Emulador", "Clave")
			Return Null
		EndIf 
		
		*-- procesa según resultado
		Do Case
		Case Emulador.TipoEmul = "N"  && no emular
			Return Null
		
		Case Emulador.TipoEmul = "D" and Occurs("_",Emulador.Valor)=2  && derivar a otro
			ln1 = at("_",Emulador.Valor)
			ln2 = at("_",Emulador.Valor,2)
			lcSistEmul = Left(Emulador.Valor,ln1-1)
			lcClaseEmul = Substr(Emulador.Valor,ln1+1,ln2-ln1-1)
			lcMetodoEmul = Rtrim(Substr(Emulador.Valor,ln2+1))
			Return Null
		
		Case Emulador.TipoEmul = "S"  && retornar ese string
			Return Rtrim(Emulador.Valor)
			
		Case Emulador.TipoEmul = "X"  && retornar ese bloque XML
			Return This.ObtenerXmlEmul( Rtrim(Emulador.Clave))
			
		Case Emulador.TipoEmul = "E" and Occurs(",",Emulador.Valor)=1  && retornar ese error
			ln1 = at(",",Emulador.Valor)
			ln2 = Val(Left(Emulador.Valor,ln1-1))
			loErr = CreateObject("Err")
			loErr.SetNew( Iif(ln2==0,-1, ln2), Rtrim(Substr(Emulador.Valor,ln1+1)),,"Emulador")
			Return Chr(255)+loErr.GetObjXml()
			
		EndCase 

		This.Err.SetNew(,"Configuración incorrecta del emulador: '"+Emulador.TipoEmul;
			+"','"+Rtrim(Emulador.Valor)+"'", lcSisClaMet)
		Return Null
	EndFunc

	*===================================================================
	Protected Function ObtenerXmlEmul( lcSisClaMet)
		* Obtiene ese bloque de EmuladorDat
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local loNode, lcRet
		
		If IsNull(This.XmlEmulDat)
			If not File("EmuladorDat.Xml")
				This.Err.SetNew( , "Archivo EmuladorDat.Xml inexistente")
			Else
				This.XmlEmulDat = CreateObjectXmlDom()
				With This.XmlEmulDat
					.loadXml(FileToStr("EmuladorDat.Xml"))
					If .parseError.errorCode # 0
						This.Err.SetNew( , .parseError.reason, "EmuladorDat.Xml")
					EndIf 
				EndWith
			EndIf 
		EndIf 
		If This.IsOk
			loNode = This.XmlEmulDat.selectSingleNode( "Root/XmlBlocks/"+lcSisClaMet+"/*")
			If IsNull(loNode)
				This.Err.SetNew(, "No se encuentra bloque en EmuladorDat.Xml", lcSisClaMet)
			Else
				lcRet = "<?xml version='1.0' encoding='windows-1252'?>"+Chr(13)+Chr(10);
					 +loNode.xml
				loNode = Null
			EndIf 
		EndIf 
		Return Iif(This.IsOk, lcRet, Null)
	EndFunc

	*===================================================================
	Protected Function GetCallData( lcApp, lcClaseEnt, lcHost, lcClsId, llFromBiz)
		* Obtiene info (Host,ClsId), los asigna a param. de output
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loRes, lc, lcAlias

		*-- busca en la lista de aplicaciones
		If This.IsOk and not Seek( Upper('app  '+lcApp), "ConfigServers")
			*-- si no encuentra toma la aplicación default
			If not Seek( Upper("app  (default)"), "ConfigServers")
				This.Err.SetNew( , "No hay server app - (default) en la configuración general")
			EndIf 
		EndIf 
		
		*-- busca en la lista de clases
		lcAlias = Iif(llFromBiz, "ConfigClases2", "ConfigClases")
		If This.IsOk and not Seek( Upper(Padr(lcApp,10)+Padr(lcClaseEnt,60)), lcAlias)
			*-- si no encuentra verifica si lista leida para esa app
			If not Seek( Upper(lcApp+"."), lcAlias)
				This.ReadClsidList( lcApp, llFromBiz)
			EndIf 
			*-- repite la búsqueda
			If This.IsOk and not Seek( Upper(Padr(lcApp,10)+Padr(lcClaseEnt,60)), lcAlias)
				This.Err.SetNew( , "Clase no registrada en lista de build ";
					+Iif(llFromBiz, "(Biz): ", "(Int): ")+lcApp+"."+lcClaseEnt)
			EndIf 
		EndIf 
		
		*-- retorna la info para el call
		If This.IsOk 
			If Evaluate(lcAlias+".Active") # 'Y'
				This.Err.SetNew( , "Clase marcada como NO ACTIVA en lista de build: "+ ConfigClases.ProgId)
			Else
				lcHost = Rtrim(ConfigServers.host)
				lcClsId = Rtrim(Evaluate(lcAlias+".ClsId"))
			EndIf 
		EndIf 
		
		Return This.IsOk
	Endproc
	
	*===================================================================
	Protected Function ReadClsidList( lcApp, llFromBiz)
		* Lee lista de CLSIDs al cursor ConfigClases o ConfigClases2
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loRes, lc, lcAlias, laVec[1,1]

		*-- verifica que tenga la lista de clases para esa app
		lc = Iif(llFromBiz,"..\"+goApp.MasterName+"\","");
			+ "Refs\"+lcApp+"_clsid.xml"
		If not File(lc)
			This.Err.SetNew( , "Falta archivo de referencias", lc)
		EndIf 
		lcAlias = Iif(llFromBiz, "ConfigClases2", "ConfigClases")
		
		*-- lee lista de clases 
		If This.IsOk
			loRes = CreateObject("CRes")
			With loRes
				.SetTableDef( "Classes", , ,lcAlias)
				.Load(FileToStr(lc),.T.)
				If .Err.Value # 0 
					This.Err.SetFrom( .Err)
				Else
					Select (lcAlias)
					Replace for Empty(AppId);
						AppId with lcApp, Class with Substr(ProgId,At('.',ProgId)+1)
				EndIf
			EndWith 
			loRes = loRes.Release()
		EndIf 

		Return This.IsOk
	Endproc
	
	*==============================================================
	Protected Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Used("ConfigServers")
			Use In ConfigServers
		Endif
		If Used("ConfigClases")
			Use In ConfigClases
		Endif
		If Used("ConfigClases2")
			Use In ConfigClases2
		EndIf
		If Used("Emulador")
			Use In Emulador
		EndIf
		This.XmlEmulDat = null
		DoDefault()
	Endproc
EndDefine 


*************************************************************************
Define class CPxyAux as CSession
* Clase auxiliar para instanciar un objeto en modo PRG en una sesion separada

	*===================================================================
	Function CreateObject( lcClase, lcPar1)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return CreateObject(lcClase, lcPar1)
	EndFunc
EndDefine 

