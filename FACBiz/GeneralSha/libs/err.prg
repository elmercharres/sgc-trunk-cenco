**************************************************************************************
* Err.Prg
* Clase universal para manejo de error
*
* OJO! Código compartido entre componentes Biz y aplicaciones de interfaz!
* OJO! Esta clase no puede tener strings a traducir!

#Include "GeneralSha\Libs\Comun.H"

**************************************************************************************
Define CLASS Err AS custom
	**********************************************************************************

	Name = "Err"

	*-- Props. correspondientes al nivel actual (superior)
	*   en el cual se está asignando el error
	Value = 0 	&& Nro. de error (0 = Ok, -1 = error genérico)
	Source = ""  && clase, form o componente en el que se interceptó
	Method = ""  && método o procedimiento en el que se interceptó
	OleExtCode = 0 && codigo extendido (OLE 2.0)
	
	*-- Props. que se arrastran o acumulan desde el nivel inferior
	*   (interno) en el cual se produjo el error
	Msg = ""	&& mensaje descriptivo del error
	Ident = "" 	&& identificador del objeto / variable / etc. que dio el error
	CallStack = ""  && lista de niveles PREVIOS (Source.method) separados por CR; se agrega por arriba
	
	*-- Props auxiliares de uso interno
	Hidden EvalCode, EvalIdent
	EvalCode = ""	&& texto a evaluar en Do, Eval()
	EvalIdent = ""	&& identificacion en el eval (ej. nombre sp)
	Protected LogErrFile
	LogErrFile = ""

	*==============================================================
	Procedure Init( lcSource)
		* En el Init asigna el Source (lo recibe u obtiene), lo conserva siempre
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		If empty(lcSource)  && obtiene clase que lo invocó
			lcSource = PROPER(prog(prog(-1)-1))
			ln = rat(".",lcSource)
			lcSource = iif(ln=0,"",left(lcSource,ln-1))
		Endif
		This.Source = lcSource
	Endproc

	*==============================================================
	Procedure SetLogErr( lcLogErrFile)
		* Habilita el logging de errores para esta instancia
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.LogErrFile = lcLogErrFile
	Endproc

	*==============================================================
	Procedure InitLogErr( lcLogErrFile)
		* Inicia (una sola vez para cada clase.metodo) el logging de errores
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		lc = JustPath(lcLogErrFile)
		If not Directory(lc)
			Md (lc)
		EndIf
		Delete File (lcLogErrFile)
		StrToFile(TToC(DateTime()),ForceExt(lcLogErrFile,"txt"))
		This.SetLogErr( lcLogErrFile)
	Endproc

	*==============================================================
	Procedure Reset
		* Reset del error: deja todo en blanco excepto 'source' (fijo, asignado en Init o posteriormente)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Value = 0
		This.Msg = ""
		This.Ident = ""
		This.CallStack = ""
		This.OleExtCode = 0
	Endproc

	*==============================================================
	Procedure SetNew( lnValue, lcMsg, lvIdent, lcMethod)
		* Set de un error nuevo (originado en este nivel)
		* Asigna las props internas
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local ln, lc
		Local lo

		This.Value = iif(empty(lnValue), -1, lnValue)
		This.Msg = iif(empty(lcMsg), "", lcMsg)
		This.Ident = IIF(VARTYPE(lvIdent)='L', "", TRANSFORM(lvIdent))
		If EMPTY(lcMethod)
			lcMethod = PROPER(prog(prog(-1)-1))+"()"
			ln = rat(".", lcMethod)
			If ln>0
				lcMethod = PROPER(subs(lcMethod, ln+1))
			Endif
		Endif
		This.Method = lcMethod
		lo = Createobject("WScript.Network")
		This.CallStack = "[Host="+lo.ComputerName+"]"
		lo = null
		If not Empty( This.LogErrFile)
			This.WriteLogErr('SetNew')
		EndIf
	Endproc


	*==============================================================
	Procedure SetFrom( loErr, lnValue)
		* Copia info del error (excepto Value) de otro objeto Err
		* recibido como parámetro
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lbErr, lcTipo
		Local ln

		This.Value     = iif(empty(lnValue),-1,lnValue)
		This.Msg       = loErr.Msg
		This.Ident     = loErr.Ident
		This.Method	= PROPER(prog(prog(-1)-1))+"()"
		ln = rat(".", This.Method)
		If ln>0
			This.Method = PROPER(subs(This.Method, ln+1))
		Endif
		This.CallStack = loErr.GetCurrCallText()+CHR(13)+loErr.CallStack
		If not Empty( This.LogErrFile)
			This.WriteLogErr('SetFrom')
		EndIf

	Endproc

	*==============================================================
	Procedure GetMsgText( llIncluirSource)
		* Arma el texto del mensaje de error en la forma:
		* 			msg: ident
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		lcRet = "" 

		If not empty(This.Msg)
			lcRet = lcRet+This.Msg
			If not empty(This.Ident)
				lcRet = lcRet+CHR(13)+This.Ident
			Endif
		EndIf
		If llIncluirSource
			lcRet = lcRet+Chr(13)+This.Source+"."+This.Method
		EndIf 
		Return lcRet
	Endproc

	*==============================================================
	Procedure GetCallStackText( llIncluirActual)
		* Arma el texto del CallStack
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return IIF(llIncluirActual,This.GetCurrCallText()+CHR(13),"");
			+This.CallStack
	Endproc

	*==============================================================
	Procedure GetCurrCallText()
		* Arma el texto del el source/method/nro.err actual
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet
		lcRet = This.Source+"."+This.Method
		If This.Value # -1
			lcRet = lcRet+"  - Error "+TRANSFORM(This.Value)
		Endif
		Return lcRet

	Endproc

	*==============================================================
	Procedure ComReturnError()
		* Asigna la estructura COM de errores y cancela la ejecucion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		ComReturnError(This.GetCallStackText(.T.),This.GetMsgText())

	Endproc

	*==============================================================
	Function GetObjXml()
		* Retorna XML con las propiedades publicas del objeto
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loDoc as MSXML2.DOMDocument30
		Local loNode as MSXML2.IXMLDOMNode
		Local loN as MSXML2.IXMLDOMNode
		Local lc
		
		loDoc = CreateObjectXmlDom()
		loDoc.appendChild( loDoc.createProcessingInstruction("xml","version='1.0' encoding='windows-1252'"))
		loNode = loDoc.appendChild(loDoc.createElement("Root"))
		loNode = loNode.appendChild(loDoc.createElement("Err"))
		
		loN = loNode.appendChild(loDoc.createElement("callstack"))
		loN.appendChild(loDoc.createTextNode(This.CallStack))

		loN = loNode.appendChild(loDoc.createElement("ident"))
		loN.appendChild(loDoc.createTextNode(This.Ident))
		
		loN = loNode.appendChild(loDoc.createElement("method"))
		loN.appendChild(loDoc.createTextNode(This.Method))
		
		loN = loNode.appendChild(loDoc.createElement("msg"))
		loN.appendChild(loDoc.createTextNode(This.Msg))
		
		loN = loNode.appendChild(loDoc.createElement("source"))
		loN.appendChild(loDoc.createTextNode(This.Source))
		
		loN = loNode.appendChild(loDoc.createElement("value"))
		loN.appendChild(loDoc.createTextNode(This.Value))
		
		lc = loDoc.xml
		loN = null
		loNode = null
		loDoc = null
		Return lc
		
*!*			Return Iif( llNoHeader, "", ;
*!*				"<?xml version='1.0' encoding='windows-1252'?>"+chr(13)+"<Root>"+chr(13));
*!*				+"<Err>"+chr(13);
*!*				+"<callstack>"+This.ValToXml(This.CallStack)+"</callstack>"+chr(13);
*!*				+"<ident>"+This.ValToXml(This.Ident)+"</ident>"+chr(13);
*!*				+"<method>"+This.ValToXml(This.Method)+"</method>"+chr(13);
*!*				+"<msg>"+This.ValToXml(This.Msg)+"</msg>"+chr(13);
*!*				+"<source>"+This.ValToXml(This.Source)+"</source>"+chr(13);
*!*				+"<value>"+This.ValToXml(This.Value)+"</value>"+chr(13);
*!*				+"</Err>"+chr(13);
*!*				+Iif( llNoHeader, "", "</Root>"+chr(13))
	EndFunc

	*==============================================================
	Protected Function GetObjXmlNoHeader()
		* [USO INT]. Retorna XML del objeto, sin el root
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return "<Err>"+chr(13);
			+"<callstack>"+This.ValToXml(This.CallStack)+"</callstack>"+chr(13);
			+"<ident>"+This.ValToXml(This.Ident)+"</ident>"+chr(13);
			+"<method>"+This.ValToXml(This.Method)+"</method>"+chr(13);
			+"<msg>"+This.ValToXml(This.Msg)+"</msg>"+chr(13);
			+"<source>"+This.ValToXml(This.Source)+"</source>"+chr(13);
			+"<value>"+This.ValToXml(This.Value)+"</value>"+chr(13);
			+"</Err>"+chr(13)
			
	EndFunc
	*==============================================================
	Procedure WriteLogErr( lcFrom)
		* Agrega error actual al archivo de log
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, ln
		
		If File(This.LogErrFile)
			lcXml = StrTran(FileToStr(This.LogErrFile),"</xml>"+chr(13),"")
		Else
			lcXml = "<?xml version='1.0' encoding='windows-1252'?>"+chr(13)+"<xml>"+chr(13)
		EndIf
		StrToFile( lcXml + This.GetObjXmlNoHeader() + "</xml>"+chr(13), This.LogErrFile)
	Endproc

	*==============================================================
	Protected Function ValToXml( lvVal)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Return StrTran( StrTran( StrTran( Transform(lvVal),;
			'&',"&amp;"), '<',"&lt;"), '>',"&gt;")
	EndFunc

	*==============================================================
	Function Do( lcCmd, lvP1, lvP2, lcIdent)
		* Ejecuta un comando con control de error; si falla quedan cargadas
		* las propiedades del error
		* Los parametros adicionales lvP1, lvP2 sirven para pasar variables
		* (ej. ref. a objeto) que pueden usarse dentro de la expresion
		* El parametro opcional lcIdent permite indicar el identificador para caso de error
		* (p.ej. nombre del SP)
		* Ejemplo:  .Do("lvP1.Execute", loAdoCmd, , "miSP")
		* Retorna T si Ok, F si error
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		This.Reset
		lc = Program(Program(-1)-1)
		lc = Substr(lc,Rat(".",lc)+1)+"()"
		This.EvalCode = Proper(lc)+Chr(13)+'Err.Do("'+lcCmd+'")'
		This.EvalIdent = Iif(Empty(lcIdent),'',lcIdent)
		&lcCmd
		This.EvalCode = ""
		This.EvalIdent = ""
		Return Empty(This.Value)
	Endproc

	*==============================================================
	Function Eval( lcExpr, lvP1, lvP2, lcIdent)
		* Evalua una expresión con control de error; si falla quedan cargadas
		* las propiedades del error
		* Los parametros adicionales lvP1, lvP2 sirven para pasar variables
		* (ej. ref. a objeto) que pueden usarse dentro de la expresion
		* El parametro opcional lcIdent permite indicar el identificador para caso de error
		* (p.ej. nombre del SP)
		* Ejemplo:  loRs = .Eval("lvP1.Execute()", loAdoCmd, ,"miSP")
		* Retorna el resultado de la expresion (NULL si error)
		* SIEMPRE debe testearse el .Value del error!
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lvRet, lc

		This.Reset
		lc = Program(Program(-1)-1)
		lc = Substr(lc,Rat(".",lc)+1)+"()"
		This.EvalCode = Proper(lc)+Chr(13)+'Err.Eval("'+lcExpr+'")'
		This.EvalIdent = Iif(Empty(lcIdent),'',lcIdent)
		lvRet = Evaluate(lcExpr)
		This.EvalCode = ""
		This.EvalIdent = ""
		Return Iif(Empty(This.Value), lvRet, NULL)
	Endproc


	*==============================================================
	Protected Procedure Error( lnError, lcMethod, lnLine)
		* (de USO INTERNO) Manejo de error para Do(), Eval()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local laVec[1,7], lnCant
		
		If not Empty(This.EvalCode) Then
			*-- Procesa error en Do(), Eval()
			This.SetNew( lnError, Message(),This.EvalIdent,This.EvalCode)
		Else
			*-- Procesa error en otro metodo (no debería pasar!)
			This.SetNew( lnError, Message()+Chr(13)+": "+lcMethod+" ("+Transform(lnLine)+")", Message(1))
		EndIf
		*-- errores de OLE: asigna cod. extendido
		If InList(lnError,1427,1429) and AError(laVec) > 0 and VarType(laVec[1,7])='N'
			This.OleExtCode = laVec[1,7]
		EndIf 
	Endproc


Enddefine
**************************************************************************************
