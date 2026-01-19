* Clase: PxyWeb
* Objetos Proxy para acceso "desconectado" a páginas Web

#Include "GeneralSha\Libs\Comun.H"

Define class CPxyWeb as CBase

	Sistema = ""

	*===================================================================
	Procedure Init( lcSistema, lcClaseEnt, lcSvcName, lcSvcUrl)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not DoDefault()
			Return .F.
		EndIf 
		This.Sistema = lcSistema
	Endproc

	*===================================================================
	Procedure Prepare()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return .t.
	Endproc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		DoDefault()
	Endproc

	*===================================================================
	Function Invocar( loRes, lcUrl,lcParams)
		* Invoca mediante XmlHttp a la página especificada
		* - loRes: si no es null, carga los datos recibidos en este objeto resource
		* - lcUrl: URL relativa a la ubicacion base de las aplicaciones SGC, por ej.:
		*   "SgcMenu/General/ListarProcesosAutomaticos.aspx"
		* - lcParams [opcional]: puede ser una lista del tipo
		*   "param1=value&param2=value&..."
		* - Retorno: null si se pasó un loRes, o un objeto XMLDOM con el XML recibido
		* IMPORTANTE: siempre debe testearse el .Err de este objeto (no el valor
		* retornado) ya que la falla puede haberse dado en la invocación.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc, loXmlHttp, loDoc, loMouse, loCrono, loErr
		Local loErr2

		*-- preparacion
		This.Err.Reset
		loMouse = CreateObject("MouseWait")  && establece mouse de espera
		loCrono = goApp.IniciarCrono("PxyWeb.Invocar", lcUrl)

		lc = ""
		If not goApp.PxyMgr.GetServer("WEB","(default)",@lc)
			This.Err.SetNew(,"Falta asignar elemento servertype='web' en ConfigSG_Ambiente.xml")
		Else
			lcUrl = "http://"+lc+"/"+lcUrl
			If not Empty(lcParams)
				lcUrl = lcUrl+Iif('?'$lcUrl,'&','?')+lcParams
			EndIf 
		EndIf 

		*-- realiza la invocación
		If This.IsOk
			loErr2 = CreateObject("Err")
			loXmlHttp = loErr2.Eval("CreateObject('Microsoft.XMLHTTP')")
			If loErr2.Value <> 0
				This.Err.SetFrom(loErr2, loErr2.Value)
			EndIf
		EndIf
		
		If This.IsOk
			loErr2.Do("lvP1.open('GET', '" + lcUrl + "', .F.)", loXmlHttp)
			If loErr2.Value <> 0
				This.Err.SetFrom(loErr2, loErr2.Value)
			EndIf
		EndIf
		
		If This.IsOk
			Doevents
			loErr2.Do("lvP1.send()", loXmlHttp)
			Doevents
			If loErr2.Value <> 0
				This.Err.SetFrom(loErr2, loErr2.Value)
			EndIf
		EndIf

		If This.IsOk
			goApp.RegistrarCrono(loCrono, "Retorno de invocación Web")

			If loXmlHttp.status # 200
				This.Err.SetNew(loXmlHttp.status, Transform(loXmlHttp.status) + " - " + loXmlHttp.statusText, lcUrl)
			EndIf
		EndIf


*GL*			*-- realiza la invocación
*GL*			If This.IsOk 
*GL*				loXmlHttp = CreateObject("Microsoft.XMLHTTP")
*GL*				loXmlHttp.open("GET",lcUrl,.F.)
*GL*				Doevents 
*GL*				loXmlHttp.send
*GL*				Doevents 
*GL*				goApp.RegistrarCrono( loCrono, "Retorno de invocación Web")

*GL*				If loXmlHttp.status # 200
*GL*					This.Err.SetNew( loXmlHttp.status, Transform(loXmlHttp.status) + " - " + loXmlHttp.statusText, lcUrl)
*GL*				EndIf 
*GL*			EndIf 


		*-- verifica el resultado
		If This.IsOk 
			loDoc = loXmlHttp.responseXml
			If Vartype(loDoc) # 'O' or IsNull(loDoc.firstChild)
				This.Err.SetNew( , "XML inválido" + Chr(13) + loDoc.parseError.reason, lcUrl)
			Else
				If Not IsNull(loDoc.selectSingleNode("/Root/Err"))
					* Si devuelve XML de tipo error:
                    *<?xml version="1.0"?>
                    *<Root><Err>
                    *<callstack>[Host=d712srtec06]</callstack>
                    *<ident>identificador</ident>
                    *<method>metodo</method>
                    *<msg>este es el mensaje</msg>
                    *<source>clase</source>
                    *<value>4</value>
                    *</Err></Root>
					
					With CreateObject("CGenXml")
						loErr = .XmlToObject(loDoc, CreateObject("Err"))
						If .lError or loErr.Value = 0
							This.Err.SetNew( , "Error al recuperar XMLErr: "+.cErrorMsg,lcUrl)
						Else
							This.Err.SetFrom(loErr, loErr.Value)
						EndIf
					EndWith  
				EndIf
			EndIf
		EndIf
	
		*-- si corresponde carga retorno en el resource
		If This.IsOk and not IsNull(loRes)
			If not loRes.Load(loDoc)
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			EndIf 
		EndIf

		*-- retorna
		goApp.TerminarCrono(loCrono)
		
		loMouse = Null   && restablece mouse normal
		loErr2 = Null
		loErr = Null
		loXmlHttp = Null
		loDoc = Null
		loCrono = Null
		
		Return Iif(This.IsOk, loRes, Null)
	EndFunc
	
EndDefine 
*************************************************************************
