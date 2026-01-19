* Clase: PxySvc
* Objetos Proxy para la invocación de servicios en .NET
* a traves del VfpDispatcher

#Include "GeneralSha\Libs\Comun.H"

DO progs\main && para pruebas

Define class CPxySvc as CBase

	Sistema = ""
	ClaseEnt = ""
	Url = ""
	
	XmlDom = NULL

	*===================================================================
	Procedure Init( lcSistema, lcClaseEnt)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		If not DoDefault()
			Return .F.
		EndIf 
		This.Sistema = lcSistema
		This.ClaseEnt = lcClaseEnt
	Endproc
		
	*===================================================================
	Procedure Prepare()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		lc = ""
		If not goApp.PxyMgr.GetServer("SVC","(default)",@lc)
			This.Err.SetNew(,"Falta asignar elemento servertype='svc' en ConfigSG_Ambiente.xml")
			Return .f.
		EndIf 
		this.Url = "http://"+lc+"/SgcWseIntK/VfpDispatcher.asmx?WSDL"
		
		Return .t.
	Endproc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.XmlDom = Null  && no tiene método Release
		DoDefault()
	Endproc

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

		Local lnCantPar, ln, lcExpCall, lcReqFormats, loRes, lcComServer
		Local loEntidad, lcXmlErr, lcResult, loErr, lcTerminal, lcFile
		Local lcOnErr, llModoPrg, loCrono, lcClaseMet, lnLen, lcSize
		Local lcSistEmul, lcClaseEmul, lcMetodoEmul, lcRetEmul, lc
		Local loMouse
		
		Local loSOAP
		Local loDoc as MSXML2.IXMLDOMDocument2
		Local loXmlRet as MSXML2.IXMLDOMNode
		Local loNode as MSXML2.IXMLDOMNode
		Local loNode2 as MSXML2.IXMLDOMNode

		*-- preparacion
		This.Err.Reset

		loSOAP = CREATEOBJECT("wwSOAP")
		loDoc = CREATEOBJECT("MSXML2.DomDocument")
		lcNspc = 'http://disco.com.ar/VfpDispatcherRequest.xsd'
		
		loRoot = loDoc.appendChild(loDoc.createNode(1,"VfpDispatcherRequest", lcNspc))
		
		loNode = loRoot.appendChild( loDoc.createNode(1,"ServiceName", lcNspc))
		loNode.text = "Sgc."+this.Sistema+"."+this.ClaseEnt

		loNode = loRoot.appendChild(loDoc.createNode(1,"OperationName", lcNspc))
		loNode.text = lcMetodo

		loNode = loRoot.appendChild(loDoc.createNode(1,"SvcToken", lcNspc))
		loIP = CREATE("wwIPStuff")
		lc = "disco\jmarcena"
		lc2 = ""
		For i=1 to Len(lc)
			lc2 = lc2+Chr(254-Asc(Substr(lc,i,1)))
		EndFor 
		loNode.text = loIP.Base64Encode(lc2)
		loIP = null

		lnCantPar = pcount()-2
		For ln=1 to lnCantPar
			loNode = loRoot.appendChild(loDoc.createNode(1,"Parameter", lcNspc))
			lcType = Type("lvP"+Transform(ln))
			lvValue = Evaluate("lvP"+Transform(ln))
			loNode2 = loNode.appendChild(loDoc.createNode(1,"VfpType", lcNspc))
			loNode2.appendChild(loDoc.createTextNode(lcType))
			loNode2 = loNode.appendChild(loDoc.createNode(1,"Value", lcNspc))
			If lcType = "N" or lcType = "C"
				loNode2.appendChild(loDoc.createTextNode(Transform(lvValue)))
			Else
				If lcType = "O"
					Error "Tipo de parámetro no implementado aún"					
				EndIf 
			EndIf 
		Next
		
		loSOAP.ParseServiceWSDL(this.Url)
		If loSOAP.lError
		   This.Err.SetNew(-1,loSoap.cErrorMsg)
		   loSoap = null
		   Return null
		EndIf 
		loSOAP.AddParameter("xmlReq",loRoot)
		loXmlRet = loSOAP.CallWSDLMethod("Execute")
		loSoap.oHttp = null
		loSoap.oSDL = null
		loSoap.oWSDLMethod = null
		If loSOAP.lError
		   This.Err.SetNew(-1,"Error al conectarse con el servicio: "+loSoap.cErrorMsg)
		   loSoap = null
		   Return null
		EndIf 
		loSoap = null
		MessageBox(loXmlRet.xml)

		loNode = loXmlRet.childNodes[0].selectSingleNode("ReturnCode")
		lnRetCode = Iif(loNode=null,0,Val(loNode.text))
		If lnRetCode # 0 then
			loNode = loXmlRet.childNodes[0].selectSingleNode("Message")
			lcMessage = Iif(loNode=null,"",loNode.text)
			This.Err.SetNew(lnRetCode,lcMessage)
			Return null
		EndIf 
		
		Local loRes
		loRes =Iif(Vartype(lvRes)='O', lvRes, Null)
		If not IsNull(loRes)
			If loRes.HasTablesStruct()
				loRes.CreateFromStruct()
			Else
				Error "No contemplado"
				*-- no necesita info estructura: determina el formato
				If loRes.DefaultTableType = 'R'  && RS ADO
					lcReqFormats = 'DS.ADO'  && igual requiere ADO completo!
				Else
					lcReqFormats = 'TS.ATT,TS.ELE'  && lista de opciones válidas
				Endif
			Endif
		EndIf
		
		lcAlias = loRes.GetAlias(0)
		loNode = loXmlRet.childNodes[0].selectSingleNode("Data")
		XMLToCursor(loNode.childNodes[0].xml,lcAlias)
		Select (lcAlias)
		Browse 
		Return .T.
		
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
			lnCantPar = pcount()-2
			lcExpCall = "loEntidad."+lcMetodoEmul+"(@lcXmlErr,lcTerminal,lcReqFormats"
			For ln=1 to lnCantPar
				lcExpCall = lcExpCall+",lvP"+tran(ln)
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
		Endif
	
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
						This.Err.SetNew( paVecErr[1,7],Iif(Empty(paVecErr[1,3]),Transform(paVecErr[1,2]),paVecErr[1,3]),paVecErr[1,4],;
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
		Endif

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
	
EndDefine 
*************************************************************************	
