* CRes.Prg
* Clase base del resource (CRes) y sus nodos (TableDef, TableInfo)
*
* OJO! Código compartido entre componentes Biz y aplicaciones de interfaz!

#Include CRes.H

*************************************************************************
Define Class CRes as CBase
	* Resource
	*************************************************************************

	*-- predefiniciones antes de cargar
	DefaultTableType = 'C'	&& para Load: Cursor, Rs ADO, 'X' para dejar como XML
	EnableBuffering = .F.   && asignar en .T. para que en el Load se habilite buffering
	SeparateRsDel = .F.     && asignar en .T. para que en el Load cargue reg.deleted por separado
	CompatConvers = .F.     && compatibilidad con mecanismo anterior de conversion (no XMLToCursor)
	RootName = "Root"  		&& nombre del nodo Root (puede reasignarse)
	TablesXPath = "Tables"  && XPath con ubicacion de tablas (puede reasignarse, ej Pepe/Tables)
   							&& pero OJO! solo para lectura (siempre graba en /*/Tables)
   	AllowTablesAsXml = .F.  && permitir que si no puede cargar tablas las deje como XML
   	KeepXml = .F.			&& no eliminar nodos XML de las tablas cargadas
   	
	Protected TableDef[5]
	TableDef = Null			&& array de objetos TableDef: predefinic. antes de Load
	TableDefCount = 0		&& cantidad de tablas predefinidas
	*-- informacion de los datos realmente cargados
	*   El contenido es la suma de Tables + Doc (Xml) + StrData
	Protected TableInfo[5]
	TableInfo = Null 		&& array de objetos TableInfo: tablas reales (Rs o Curs)
	TableInfoCount = 0		&& cantidad de tablas
	Doc = Null				&& XMLDOM document (opcional) con el contenido "no tabla"
	Protected StrData
	StrData = ""			&& datos adic. formateados como string ("caja negra") SIN Root
	*-- propiedades para subclases 
	DefaultMethod = ""
	*-- otras props.
	Protected StrFormats
	StrFormats = ""			&& lista (sep.por CR) de formatos presentes en StrData
	ReqFormats = ""			&& lista (sep.por CR) de formatos aceptados por el cliente
	ReqFormatsUpda = ""		&& lista (sep.por CR) de formatos de update aceptados por el cliente
	Hidden GenXml
	GenXml = Null			&& (manejada internamente) usar GetGenXml() en los métodos
	Hidden SaveUpda
	SaveUpda = .f.			&& (manejada internamente) 
	Protected AliasList
	AliasList = ""

	*===================================================================
	Function Init( loGlobal, lcCaller)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not DoDefault()
			Return .f.
		EndIf 
		
		If Vartype(loGlobal)='O' 
			*-- habilita logging de errores en su objeto error
			if not Empty(loGlobal.LogErrFile)
				This.Err.SetLogErr(loGlobal.LogErrFile)
			EndIf 
			*-- habilita logging de instancias en su clase base
			If not Empty(loGlobal.LogObjFile)
				If (Empty(lcCaller))
					lcCaller = Program(Program(-1)-1)
				EndIf 
				This.SetLogObj( loGlobal.LogObjFile, loGlobal.LogObjApp, lcCaller)
			EndIf 
		EndIf 
        
		This.SetupTables
	Endfunc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		
		This.Reset  && primero reset de sus objetos dinamicos
		This.GenXml = Null  && no tiene Release
		For ln = 1 to Alen(This.TableDef)
			This.TableDef[ln] = Null   && no tiene Release
		Next
		DoDefault()
	Endproc

	*===================================================================
	Function SetupTables( )
		* (hook) para ser completado en subclases especializadas
		* Agrega definicion de tablas; por ej.:
		* 		This.SetTableDef( 0, , , , "IdLocal I, Nombre C(30)")
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return .t.
	Endfunc

	*===================================================================
	Function Reset()
		* Vacia las tablas, buffers, etc. (EXCEPTO las definiciones en TableDef)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		
		For ln = 1 to Alen(This.TableInfo)
			This.TableInfo[ln] = Null   && no tiene Release
		Next
		This.TableInfoCount = 0
		This.Doc = NULL
		This.StrData = ""
		Return .t.
	Endfunc

	*===================================================================
	Function SetReqFormats( lcReqFormats)
		* Invocado (normalmente en el server) para restringir los formatos
		* de salida segun lo requerido por el cliente
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ReqFormats = Strtran(lcReqFormats, ',', Chr(13))
	Endfunc

	*===================================================================
	Function SetTableDef(lvRef, lcType, lcFormat, lcAlias, lcStruct, lcNewName, lcOrder)
		* Crea / modifica una predefinicion antes del Load del string XML
		* - lvRef es el número [BASE CERO!] o nombre de la tabla en el XML
		* - Los demás parámetros son opcionales; lo que no se especifique
		*   se deja en BLANCO, para usar los defaults
		* Si se vuelve a invocar para un mismo lvRef, modifica la def.existente
		* MANEJO DE ERROR: no debe fallar (Raise Error)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lo

		*-- busca si ya existe, si no la agrega
		lo = This.GetTableDef( lvRef)
		If IsNull(lo) Then
			lo = This.AddTableDef()
		Endif

		*-- almacena los datos recibidos
		With lo
			.Ref = lvRef
			If Not Empty(lcType)
				.Type = lcType
			Endif
			If Not Empty(lcNewName)
				.NewName = lcNewName
			Endif
			If Not Empty(lcFormat)
				.Format = lcFormat
			Endif
			If Not Empty(lcAlias)
				.Alias = lcAlias
			Endif
			If Not Empty(lcStruct)
				.Struct = lcStruct
			Endif
			If Not Empty(lcOrder)
				.Order = lcOrder
			Endif
		Endwith
		Return .t.
	Endfunc

	*===================================================================
	Function CreateFromStruct( )
		* Recorre tablas definidas con estructura (TableDef)
		* y crea vacios todos los cursores que no existen, 
		* los incluye en el resource
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lnPos, loTableDef, lc

		*-- recorre el vector 
		For lnPos = 1 to This.TableDefCount
			loTableDef = This.TableDef[lnPos]
			
			If not Empty(loTableDef.Alias) and not Empty(loTableDef.Struct);
					and not Used(loTableDef.Alias)
				lc = loTableDef.Struct
				Create Cursor (loTableDef.Alias) (&lc.) 
				This.AddCursor( loTableDef.Alias, loTableDef.Alias)
			Endif
		Next
		Return .t.
	Endfunc

	*===================================================================
	Function AddXmlNode( lcName)
		* Invocado para agregar un nodo suelto (no tabla) de tipo Nodo
		* Retorna el puntero al elemento creado (con ese nombre)
		* Si ya existe ese elemento devuelve el puntero al mismo
		* OJO! Es case-sensitive !
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode as MSXML2.IXMLDOMNode
		If IsNull(This.Doc)
			This.Doc = CreateObjectXmlDom()
			This.Doc.appendChild( This.Doc.createElement( "Root"))
		EndIf 
		loNode = This.Doc.selectSingleNode("/Root/"+lcName)
		If IsNull(loNode)
			loNode = This.Doc.createElement( lcName)
			This.Doc.documentElement.appendChild( loNode)
		EndIf
		Return loNode
	Endfunc

	*===================================================================
	Function AddXmlTextNode( lcName, lcValue)
		* Invocado para agregar un nodo suelto (no tabla) de tipo texto
		* Si ya existe ese elemento reemplaza el valor
		* OJO! Es case-sensitive !
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode
		
		If IsNull(This.Doc)
			This.Doc = CreateObjectXmlDom()
			This.Doc.appendChild( This.Doc.createElement( "Root"))
		EndIf 
		loNode = This.Doc.selectSingleNode("/Root/"+lcName)
		If IsNull(loNode)
			loNode = This.Doc.createElement( lcName)
			loNode.appendChild( This.Doc.createTextNode( lcValue))
			This.Doc.documentElement.appendChild( loNode)
		Else
			If loNode.childNodes.length > 0 ;
					and loNode.firstChild.nodeTypeString = "text"
				loNode.firstChild.nodeValue = lcValue
			Else
				loNode.appendChild( This.Doc.createTextNode( lcValue))
			EndIf 
		EndIf
		loNode = Null
	Endfunc

	*===================================================================
	Function GetXmlTextNode( lcName, lvNullValue)
		* Consulta el valor de un nodo suelto (no tabla) de tipo texto
		* Si no existe y se especificó lvNullValue, retorna eso (sin error)
		* Si no existe y NO se especificó lvNullValue retorna Null y asigna error
		* OJO! Es case-sensitive !
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode 

		loNode = This.Doc.selectSingleNode("Root/"+lcName)
		If IsNull(loNode)
			If Pcount() >= 2
				Return lvNullValue		
			Else
				This.Err.SetNew(, "Falta el nodo Root/"+lcName)
				Return Null
			EndIf 
		EndIf
		Return loNode.text
	Endfunc

	*===================================================================
	Function Load( lvXml, llAppendRows, lcTables)
		* Carga el resource completo a partir de un string o documento XML
		* con deteccion y conversion de las tablas (segun DefaultTableType)
		* - Si se pasa un objeto, debe ser el documento completo (XMLDOM
		*   Document, incluyendo el nivel Root); internamente se modifica
		*   ese objeto y puede o no guardarse una referencia al mismo.
		* - Si se especifica llAppendRows y las tablas ya existen, las filas
		*   se adicionan en lugar de reemplazar las existentes (default)
		*   Esto sólo se aplica a cursores, no recordsets ADO
		* - si se especifica lcTables (lista separada por comas) solo 
		*   carga esas tablas; si se indica "-" no carga ninguna.
		*   Las tablas no cargadas quedan en el XML del documento
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loTableDef, lnLeerTablas, lnLoad, lnIdx, lnSkip
		Local loDoc as MSXML.IXMLDOMDocument
		Local loRoot as MSXML.IXMLDOMNode
		Local loNode as MSXML.IXMLDOMNode
		Local loNode2 as MSXML.IXMLDOMNode
		Local lo as MSXML.IXMLDOMNode
		Local loNodeList as MSXML2.IXMLDOMNodeList
		Local lcTableName, lcFormat

		This.Err.Reset
		This.AliasList = ""

		*-- si es string, convierte a documento XMLDom
		If type("lvXml") = 'O' Then
			loDoc = lvXml
		Else
			loDoc = CreateObjectXmlDom()
			loDoc.LoadXml( lvXml)
			If loDoc.parseError.errorCode # 0 Then
				This.Err.SetNew( -1, "Error en datos XML:"+CHR(13);
					+loDoc.parseError.reason)
			Endif
		EndIf

		*-- verifica XML
		If This.IsOk Then
			loRoot = loDoc.documentElement
			Do Case 
			Case IsNull(loRoot)
				This.Err.SetNew( -1, "XML vacío")

			Case This.DefaultTableType = 'X' 
				lnLeerTablas = 0  && dejar todo como XML
				
			Case loRoot.nodeName = "xml" and not IsNull(loRoot.selectSingleNode("s:Schema"))
				lnLeerTablas = 1  && es UN bloque de ADO XML
			
			Case loRoot.nodeName = This.RootName && es un Resource multitabla normal
				lnLeerTablas = Iif(IsNull(loRoot.selectSingleNode(This.TablesXPath)),0,2)

			Otherwise
				This.Err.SetNew( -1, "Nodo Root inválido en datos XML", loRoot.nodeName)
			EndCase
		Endif

		*-- procesa tabla (unica) en ADO XML
		If This.IsOk and lnLeerTablas = 1 Then
			*-- incorpora una tabla (como Cursor o Rs)
			This.LoadTable( loRoot, "Table1", 0, "XD.ADO", llAppendRows)
		Endif

		*-- procesa tablas en resource multitabla
		If This.IsOk and lnLeerTablas = 2 Then
		
			*-- itera hasta agotar los nodos Tables
			lnIdx = This.TableInfoCount
			lnSkip = 0
			Do While .T.
				If lnSkip = 0
					loNode = loRoot.selectSingleNode(This.TablesXPath+"/*")
					If IsNull(loNode)
						Exit
					EndIf
				Else
					loNodeList = loRoot.selectNodes(This.TablesXPath+"/*")
					If loNodeList.length < lnSkip+1
						Exit
					EndIf
					loNode = loNodeList.item( lnSkip)
				EndIf 
				lcTableName = loNode.nodeName
				
				*-- importa la tabla [si está en la lista]
				If Empty(lcTables) or Atc(","+lcTableName+",", ","+Alltrim(lcTables)+",") > 0

					*-- obtiene formato para importar (del nodo Tables superior)
					lo = loNode.parentNode.attributes.getNamedItem("Format")
					lcFormat = Iif(IsNull(lo),"", lo.nodeValue)
					lo = Null
					
					*-- incorpora la tabla y elimina el nodo
					lnLoad = This.LoadTable( loNode, lcTableName, lnIdx, lcFormat, llAppendRows)
					If lnLoad < 0
						Exit
					EndIf
				Else
					lnLoad = 0
				EndIf
				
				If lnLoad = 0  && no fue cargada
					lnSkip = lnSkip + 1
				Else
					If This.KeepXml
						lnSkip = lnSkip + 1
					Else
						loNode2 = loNode.parentNode
						loNode2.removeChild( loNode)
						loNode = Null
						If loNode2.childNodes.length = 0  && si está vacio, elimina el grupo <Tables>
							loNode = loNode2.parentNode
							loNode.removeChild( loNode2)
						EndIf
						loNode2 = Null
					EndIf 
					lnIdx = lnIdx+1
				EndIf
				loNode = Null
				
			EndDo
			loNodeList = Null
		Endif

		*-- si quedó algo en el Doc XML, lo conserva
		If This.IsOk And loRoot.childNodes.length > 0 And lnLeerTablas # 1 Then
			This.Doc = loDoc
		EndIf
		Store Null to loDoc, loRoot, lo, loNode

		Return This.IsOk
	Endfunc

	*===================================================================
	Function LoadAny( lvXml)
		* Carga cualquier XML en la propiedad This.Doc
		* - Si se pasa un string, realiza el parsing
		* - Si se pasa un objeto, debe ser el documento completo (XMLDOM
		*   Document, incluyendo el nivel Root)
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loDoc as MSXML.IXMLDOMDocument

		This.Err.Reset

		If type("lvXml") = 'O' Then
			*-- si es objeto, valida su tipo
			If PemStatus(lvXml,"nodeTypeString",5) and lvXml.nodeTypeString == "document"
				loDoc = lvXml
			Else
				This.Err.SetNew( , "Objeto inválido en LoadAny: no es XMLDOM")
			EndIf 
		Else
			*-- si es string, convierte a documento XMLDom
			loDoc = CreateObjectXmlDom()
			loDoc.LoadXml( lvXml)
			If loDoc.parseError.errorCode # 0 Then
				This.Err.SetNew( , "Error en datos XML:"+CHR(13);
					+loDoc.parseError.reason)
			Endif
		EndIf

		If This.IsOk Then
			This.Doc = loDoc
		EndIf
		Store null to loDoc

		Return This.IsOk
	Endfunc

	*===================================================================
	Function NodeToCursor( lcXPath, lcAlias, lcSchemaFPath)
		* Busca el nodo indicado dentro del XML actualmente cargado (This.Doc)
		* y lo convierte en cursor mediante la función XmlToCursor
		* Si se incluye un Schema [opcional], lo utiliza para definir la estructura exacta
		* del cursor a crear
		* Retorna .T. si Ok, o .F. (con info en Err) si fracasa
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode as MSXML2.IXMLDOMNode
		Local lcTemp, loErr
		Local loXmlTester as MSXML2.DOMDocument30 
		
		This.Err.Reset
		loErr = CreateObject("Err")
		lcTemp = Addbs(GetEnv("TEMP"))+Sys(2015)+JustFname(lcSchemaFPath)

		*-- busca el nodo
		If This.IsOk
			loNode = This.Doc.selectSingleNode( lcXPath)
			If IsNull(loNode)
				This.Err.SetNew( 11, "Error en el XML recibido: Falta '"+lcXPath+"'")
			EndIf 
		EndIf 
		
		*-- extrae schema (del Exe) a un archivo temporario en disco
		If This.IsOk and not Empty(lcSchemaFPath)
			If File(lcSchemaFPath)
				StrToFile(FileToStr(lcSchemaFPath),lcTemp)
*!*					loXmlTester = CreateObjectXmlDom()
*!*	    			loXmlTester.Load(lcTemp)
*!*					If Not Empty(loXmlTester.parseError.reason)
*!*						This.Err.SetNew( 12, loXmlTester.parseError.reason, lcTemp)
*!*					EndIf
				If This.IsOk
					* le agrega schema location
					loNode.setAttribute("xmlns:xsi","http://www.w3.org/2001/XMLSchema-instance")
					loNode.setAttribute("xsi:noNamespaceSchemaLocation",;
						"file://"+lcTemp)
				EndIf 
*!*					loXmlTester	= Null
			Else
				This.Err.SetNew( 12, "Archivo de schema inexistente", lcSchemaFPath)
			Endif
		EndIf 
		
		*-- procesa el nodo (obtiene XML y lo convierte)
		If This.IsOk
			If not loErr.Do("XMLToCursor(lvP1.xml,'"+lcAlias+"')", loNode)
				This.Err.SetFrom( loErr)
			EndIf 
		EndIf 
		
		*-- quita el nodo del XML
		If This.IsOk
			loNode.parentNode.removeChild( loNode)
		EndIf 
		
		*-- termina
		loNode = null
		Delete File (lcTemp)
		Return This.IsOk
	Endfunc

	*===================================================================
	Protected Function LoadTable( loNode, lcTableName, lnIdx, lcFormat, llAppendRows)
		* (de USO INTERNO) Analiza y carga una tabla individual
		* Retorna 1 si obtuvo una tabla; 0 si no la obtuvo pero permite dejar XML,
		* o -1 si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -


		Local loTableDef, loNode2, lc, lnLoad

		* StrToFile(loNode.Xml,"temp\"+lcTableName+".xml")
		
		*-- obtiene información de TableDef o defaults [ELSE]
		loTableDef = This.GetTableDef( lcTableName) && primero busca por nombre
		If IsNull(loTableDef)
			loTableDef = This.GetTableDef( lnIdx) && despues busca por número
			If Not IsNull(loTableDef) 
				lc = Iif(Empty(loTableDef.Alias),loTableDef.NewName,loTableDef.Alias)
				* si la encontró y especificaba nombre, lo incluye en lista
				* de cursores que NO puede usar por nombre para otra tabla
				* del mismo resource
				If not Empty(lc)
					This.AliasList = This.AliasList+Upper(lc)+Chr(13)
				EndIf 
			EndIf 
		EndIf
		If IsNull(loTableDef)  && finalmente asigna defaults
			loTableDef = CreateObject("CTableDef")
		Endif

		*-- completa algunos datos en la definicion
		With loTableDef
			If Empty(.Type) Then && si ignora el tipo asigna el default
				.Type = This.DefaultTableType
			Endif
			If Not Empty(lcFormat) Then && si viene especificado el formato usa ese
				.Format = lcFormat
			Endif
			If Empty(.NewName) Then && si no especifica nombre usa el del nodo Xml
				.NewName = lcTableName
			Endif
			If Empty(.Alias) Then  && si no especifica alias usa el mismo nombre
				.Alias = .NewName
			Endif
		Endwith

		*-- procesa segun tipo de tabla a cargar
		Do Case
		*-- Cursor Fox
		Case loTableDef.Type = 'C'
			lnLoad = This.LoadCursor( loTableDef, loNode, llAppendRows)

		*-- Recordset ADO
		Case loTableDef.Type = 'R'
			lnLoad = This.LoadRs( loTableDef, loNode, llAppendRows)

		*-- cualquier otro valor
		Otherwise
			This.Err.SetNew( , "Tipo de tabla a cargar ausente o inválido", "'"+loTableDef.Type+"'")
		Endcase

		Store Null to loNode, loTableDef
		
		Return Iif(This.IsOk, lnLoad, -1)
	Endfunc

	*===================================================================
	Function AddRs( loRs, lcTableName)
		* Agrega un recorset (desconectado) a la lista de tablas
		* El parám. loRs es obligatorio.
		* Si se omite lcTableName asigna "TableN" (base 1) en base a la cantidad actual
		* MANEJO DE ERROR: no debe fallar (Raise Error)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- agrega y asigna elem. TableInfo
		With This.AddTableInfo()
			.Type = 'R'
			.TableName = Iif(Empty(lcTableName),"Table"+Transform(This.TableInfoCount),lcTableName)
			.Rs = loRs
			.OutName = .TableName
		Endwith

		Return .T.
	Endfunc

	*===================================================================
	Function AddCursor( lcAlias, lcTableName)
		* Agrega un recorset (desconectado) a la lista de tablas
		* Si se omite lcAlias toma el area actual
		* Si se omite lcTableName le asigna el alias especificado o actual
		* MANEJO DE ERROR: no debe fallar (Raise Error)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- agrega y asigna elem. TableInfo
		With This.AddTableInfo()
			.Type = 'C'
			.Alias = Iif(Empty(lcAlias), lower(Alias()), lcAlias)
			.TableName = Iif(Empty(lcTableName), .Alias, lcTableName)
			.OutName = .TableName
		Endwith


		Return .T.
	Endfunc

	*===================================================================
	Function AddDocNode( loXml)
		* Agrega al Doc (Xml adicional) un documento XML
		* sin conversion de tablas (va todo al Doc)
		* - El objeto puede ser un nodo o bien un documento
		*   completo (XMLDOM); en cualquier caso se usa "sólo para lectura"
		*   clonando los nodos para incluirlos en el Doc existente (o nuevo)
		* - Si el primer nivel es "Root" saltea (no incluye) ese nivel.
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode 
		
		This.Err.Reset
		
		If loXml.nodeTypeString = "document"
			loNode = loXml.documentElement
		EndIf 
		If loNode.nodeName = This.RootName
			For each loN in loNode.childNodes
				This.AddSingleNode( loN)
			Next
		Else
			This.AddSingleNode( loNode)
		EndIf 
		Return This.IsOk
	Endfunc

	*===================================================================
	Protected Function AddSingleNode( loSrc)
		* De uso interno
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		If IsNull(This.Doc)
			This.Doc = CreateObjectXmlDom()
		EndIf
		If This.Doc.childNodes.length = 0
			This.Doc.appendChild(This.Doc.createElement(This.RootName))
		EndIf
		This.Doc.documentElement.appendChild( loSrc.cloneNode(.T.))
	Endfunc

	*===================================================================
	Function SetDoc( lvXml)
		* Asigna como Doc (Xml adicional) un string o documento XML
		* sin conversion de tablas (va todo al Doc)
		* - Si se pasa un objeto, debe ser el documento completo (XMLDOM
		*   Document, incluyendo el nivel Root); internamente se almacena
		*   una referencia al mismo.
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*{falta}
		This.Err.SetNew(, Program()+" aún no implementado")

		Return This.IsOk

	Endfunc

	*===================================================================
	Function AddStr( lcStr, lcStrFormat)
		* Agrega un string (XML, sin Root) al buffer interno
		* Debe especificarse el formato del mismo (ej. "TS.ATT") para
		* validarlo contra los formatos posibles requeridos (ReqFormats)
		* Retorna .F. si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSB
		
		*-- valida el formato del string a agregar
		If Empty(lcStrFormat)
			This.Err.SetNew(, "No se especificó el formato del string XML a incorporar")
			Return .F.
		EndIf
		If not Empty(This.ReqFormats) and ;
				not (lcStrFormat$This.ReqFormats or "*"$This.ReqFormats) 
			This.Err.SetNew(, "Formato XML generado no coincide con el requerido")
			Return .F.
		EndIf 
		
		*-- agrega el formato a la lista y el string al buffer
		If not lcStrFormat $ This.StrFormats Then
			This.StrFormats = This.StrFormats + lcStrFormat + Chr(13)
		EndIf 

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append(This.StrData)
			.Append(lcStr)
			This.StrData = .GetString()
		EndWith
		loSB = Null

*		This.StrData = This.StrData + lcStr
		
		Return .T.
	Endfunc

	*===================================================================
	Function SelectFormat( lcFormats, lcReqFormats)
		* Revisa la lista propuesta contra la requerida (lcReqFormats)
		* Retorna la primer opcion que coincida, o "" si no hay ninguna!
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lcF
		
		lcFormats = Strtran(lcFormats, ',', Chr(13))
		For ln=1 to Memlines(lcFormats)
			lcF = Mline(lcFormats,ln)
			If lcF+Chr(13) $ lcReqFormats+Chr(13) or  "*" $ lcReqFormats
				Return lcF
			EndIf
		Next
		Return ""
	Endfunc

	*===================================================================
	Function Save( lcTables, lcTablesUpda, lnOptions)
		* Genera el string XML completo del Resource (incluyendo el
		* Header y Footer). Equivale a SaveHeader + SaveBody + SaveFooter
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		* Parámetros:
		*   lcTables [OPC] - Lista de tablas a incluir (default todas si
		*                    se omiten lcTables y lcTablesUpda)
		*   lcTablesUpda [OPC] - Lista de tablas a incluir en Updategram 
		*                        (default ninguna)
		*   lnOptions [OPC] - reSaveOptNoRoot, reSaveOptIncludeNoMod  
		*                     (ver Comun.H)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		Local lcRet, loSB
		
		lnOptions = Iif(Empty(lnOptions),0,lnOptions)
		If Empty(lcTables) and Empty(lcTablesUpda)
			lcTables = '*'
		Endif
		
		loSB = CreateObject("cStringBuilder")
		With loSB
			*-- analiza caso particulares: salvar ADO puro (sin wrapper)
			If InList(This.ReqFormats, "XD.ADO", "XU.ADO") Then
			
				.Append("<?xml version='1.0' encoding='windows-1252'?>")
				.Append(Chr(13))
				Do Case
					Case lcTables # '*' And Not ',' $ lcTables
						*lcXml = This.SaveTables( lcTables, lnOptions, '')
						.Append(This.SaveTables( lcTables, lnOptions, ''))
				
					Case This.TableInfoCount = 1 and Empty(This.StrData)
						*lcXml = This.SaveTables( This.TableInfo[1], lnOptions, '')
						.Append(This.SaveTables( This.TableInfo[1], lnOptions, ''))
				
					Case This.TableInfoCount = 0 and Not Empty(This.StrData);
							and This.StrFormats = This.ReqFormats +Chr(13)
						*lcXml = This.StrData
						.Append(This.StrData)
				
					Otherwise
						Error "Se requiere una (sola) tabla para formatos XD.ADO / XU.ADO"
				EndCase

				lcRet = .GetString()
				*Return lcRet
				*Return "<?xml version='1.0' encoding='windows-1252'?>"+Chr(13)+lcXml
			Else
				.Append(Iif(BitAnd(lnOptions,reSaveOptNoRoot)#0,"",This.SaveHeader()))
				.Append(This.SaveBody(lcTables, lcTablesUpda, lnOptions))
				.Append(Iif(BitAnd(lnOptions,reSaveOptNoRoot)#0,"",This.SaveFooter()))

				lcRet = .GetString()
			EndIf
		EndWith
		loSB = Null
		
		Return lcRet
		
*		Return Iif(BitAnd(lnOptions,reSaveOptNoRoot)#0,"",This.SaveHeader());
*			+ This.SaveBody(lcTables, lcTablesUpda, lnOptions) ;
*			+ Iif(BitAnd(lnOptions,reSaveOptNoRoot)#0,"",This.SaveFooter())
* <Root xmlns="www.disco.com.ar/Tecnologia/IfzEjemplo1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:schemaLocation="www.disco.com.ar/Tecnologia/IfzEjemplo1 IfzEjemplo1.xsd">	
	EndFunc

	*===================================================================
	Function SaveInterf( lcNombre, lcUrlSchema, lcTables)
		* Genera el string XML completo del Resource en formato de
		* "interfaz" publica (con schema)
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		* Parámetros:
		*   lcNombre - Nombre de la interfaz para asignar internamente 
		*              el namespace, ej. "IfzEjemplo1"
		*   lcUrlSchema [OPC] - Si se omite asume lcNombre con ext. XSD
		*   lcTables [OPC] - Lista de tablas a incluir (default todas)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Empty(lcTables) 
			lcTables = '*'
		Endif
		If Empty(lcNombre) 
			Error "Se requiere un nombre para la interfaz XML"
		Endif
		
		Return This.SaveHeader( lcNombre, lcUrlSchema);
			+ This.SaveBody(lcTables) ;
			+ This.SaveFooter()

	Endfunc

	*===================================================================
	Function SaveHeader( lcNombre, lcUrlSchema)
		* Genera el header del XML (tag <?xml> y <Root>)
		* Si se especifica lcNombre, especifica namespace y schema
		* Parámetros:
		*   lcNombre [OPC] - Nombre de la interfaz para asignar internamente 
		*              el namespace, ej. "IfzEjemplo1"
		*   lcUrlSchema [OPC] - Si se omite asume lcNombre con ext. XSD
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, lcNamespace
		lcXml = "<?xml version='1.0' encoding='windows-1252'?>"+Chr(13)+"<"+This.RootName
		If not Empty(lcNombre) 
			lcNamespace = "www.disco.com.ar/Tecnologia/"+lcNombre
			If Empty(lcUrlSchema) 
				lcUrlSchema = lcNombre+".Xsd"
			EndIf
			lcXml = lcXml + " xmlns='" + lcNamespace ;
				+ "' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xsi:schemaLocation='";
				+ lcNamespace + " " + lcUrlSchema + "'"
		Endif
		lcXml = lcXml + ">"+Chr(13)
		Return lcXml
	Endfunc

	*===================================================================
	Function SaveFooter( )
		* Genera el footer del XML (cierre del tag <Root>)
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return "</"+This.RootName+">"+Chr(13)
	Endfunc

	*===================================================================
	Function SaveBody(lcTables, lcTablesUpda, lnOptions)
		* Genera el string XML del Resource sin incluir Header ni Footer
		* (es útil para combinar con otros datos)
		* Equivale a SaveDoc + SaveTables + SaveStr
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		Local lcRet, loSB

		lcXml = ""
		
		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append(This.SaveDoc())

			If Empty(lcTables) and Empty(lcTablesUpda)
				lcTables = '*'
			Endif
			If Empty(lcTablesUpda)
				lcTablesUpda = ''
			Endif
			This.SaveUpda = .f.
			If not Empty(lcTables)
				*lcXml = This.SaveTables(lcTables, lnOptions, '')
				.Append(This.SaveTables(lcTables, lnOptions, ''))
			EndIf 
			If not Empty(lcTablesUpda) and lcTables#'*'
				This.SaveUpda = .t.
				*lcXml = lcXml + This.SaveTables(lcTablesUpda, lnOptions, lcTables)
				.Append(This.SaveTables(lcTablesUpda, lnOptions, lcTables))
				This.SaveUpda = .f.
			EndIf
			.Append(This.SaveStr())

			lcRet = .GetString()
		EndWith
		loSB = Null

		Return lcRet
*		Return  This.SaveDoc() + lcXml + This.SaveStr()
	Endfunc

	*===================================================================
	Protected Function SaveTables( lvRef, lnOptions, lcTablesExclude)
		* Genera el string XML de una o todas las tablas del Resource
		* Si se omite lvRef considera todas, o puede especificarse:
		* - una tabla, por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - una tabla, por nombre
		* - una lista de nombres de tablas separados por COMA
		* - '*' = todas (igual que parámetro ausente)
		* - (INTERNAMENTE) por puntero a su TableInfo
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lo, lcXml, lc
		Local loSB

		loSB = CreateObject("cStringBuilder")
		With loSB
			*-- analiza si es una o multiples tablas
			Do Case
			Case type( "lvRef") = 'O'
				*-- una tabla, por referencia
				If lvRef.Type = 'C'
					*lcXml = This.SaveCursor( lvRef, lnOptions)
					.Append(This.SaveCursor(lvRef, lnOptions))
				Else
					*lcXml = This.SaveRs( lvRef, lnOptions)
					.Append(This.SaveRs( lvRef, lnOptions))
				EndIf
				
			Case lvRef = '*'
				*-- todas las tablas
				For ln = 1 to This.TableInfoCount
					lo = This.TableInfo[ ln]
					If Empty(lcTablesExclude) or 0 = Atc(','+lo.TableName+',', ','+Alltrim(lcTablesExclude)+',')
						*lcXml = lcXml + This.SaveTables(lo, lnOptions)
						.Append(This.SaveTables(lo, lnOptions))
					EndIf 
				Next
				
			Case ',' $ lvRef
				*-- lista de tablas
				lc = Strtran(lvRef, ',', Chr(13))
				For ln = 1 to Memlines(lc)
					lo = This.GetTableInfo( Mline(lc, ln))
					If IsNull(lo)
						Error "No existe la tabla: "+Mline(lc, ln)
					Endif
					*lcXml = lcXml + This.SaveTables(lo, lnOptions)
					.Append(This.SaveTables(lo, lnOptions))
				Next
				
			Otherwise
				*-- una tabla, por nombre
				lo = This.GetTableInfo( lvRef)
				If IsNull(lo)
					Error "No existe la tabla: "+lvRef
				EndIf
				*lcXml = lcXml + This.SaveTables(lo, lnOptions)
				.Append(This.SaveTables(lo, lnOptions))
				
			EndCase

			lcXml = .GetString()
		EndWith
		loSB = Null

		Return lcXml
	Endfunc

	*===================================================================
	Function SaveDoc()
		* Genera el string del contenido adicional XML (Doc)
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		Local loSB

		loSB = CreateObject("cStringBuilder")
		With loSB
			If Not IsNull(This.Doc)
				For Each loNode In This.Doc.documentElement.childNodes
					*lcXml = lcXml+loNode.Xml+Chr(13)+Chr(10)
					.Append(loNode.Xml)
					.Append(Chr(13))
					.Append(Chr(10))
				Next
			EndIf
			lcXml = .GetString()
		EndWith
		loSB = Null

		Return lcXml
	Endfunc

	*===================================================================
	Function SaveStr()
		* Retorna el string de datos adicionales (buffer interno)
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.StrData
	Endfunc

	*===================================================================
	Function GetRs( lvRef)
		* Retorna el objeto Rs correspondiente a una tabla, especificándola:
		* - por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - o por nombre
		* Debe existir! Si es necesario, puede usarse previamente IsTable()
		* para comprobar la existencia o no de la misma.
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo

		*-- busca en el vector
		lo = This.GetTableInfo( lvRef)
		If IsNull(lo) Then
			Error "Tabla no existe en resource: " + Transform(lvRef)
		Endif
		If IsNull(lo.Rs) Then
			Error "Recordset no existe en resource: " + Transform(lvRef)
		Endif

		Return lo.Rs
	Endfunc

	*===================================================================
	Function GetRsDel( lvRef)
		* Idem GetRs, pero retorna el segundo recordset asociado a esa tabla
		* (conteniendo los registros eliminados)
		* Retorna NULL (sin error) si no hay regs. eliminados (pero existe
		* el Rs principal)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo

		*-- busca en el vector
		lo = This.GetTableInfo( lvRef)
		If IsNull(lo) Then
			Error "Tabla no existe en resource: " + Transform(lvRef)
		Endif
		If IsNull(lo.Rs) Then   && testea por el principal, no por el que retorna
			Error "Recordset no existe en resource: " + Transform(lvRef)
		Endif

		Return lo.RsDel  && este puede ser Null
	Endfunc

	*===================================================================
	Function GetAlias( lvRef)
		* Retorna el alias correspondiente a un cursor Fox, especificándolo:
		* - por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - o por nombre
		* Debe existir! Si es necesario, puede usarse previamente IsTable()
		* para comprobar la existencia o no de la misma.
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo

		*-- busca en el vector
		lo = This.GetTableInfo( lvRef)
		If IsNull(lo) Then
			Error "Tabla "  + Transform(lvRef) + " no existe en el resource"
		Endif
		Return lo.Alias
	Endfunc

	*===================================================================
	Function IsTable( lvRef)
		* Verifica la existencia de una tabla, especificándola:
		* - por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - o por nombre
		* Retorna .T. o .F. sin asignar info de error.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return Not IsNull(This.GetTableInfo( lvRef))
	Endfunc


	*===================================================================
	Function HasTablesStruct()
		* Retorna .T. (ya dispone de la estructura) si:
		* - existe al menos una predefinicion con estructura
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			If This.TableInfoCount > 0 Then
*!*				Return .t.
*!*			EndIf
		For ln = 1 to This.TableDefCount
			If not Empty(This.TableDef[ln].Struct) Then
				Return .t.
			EndIf
		EndFor
		Return .f.
	Endfunc

	*===================================================================
	Function SetTableInfo(lvRef, lcOutName)
		* Modifica el nombre y/o formato de output de una tabla (C o R) existente
		* - lvRef es el número [BASE CERO!] o TableName de la tabla en TableInfo
		* - Los demás parámetros son opcionales; lo que no se especifique no se modifica
		* MANEJO DE ERROR: no debe fallar (Raise Error)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lo

		*-- busca en el vector
		lo = This.GetTableInfo( lvRef)
		If IsNull(lo) Then
			Error "Tabla "  + Transform(lvRef) + " no existe en el resource"
		Endif

		*-- almacena los datos recibidos
		With lo
			If Not Empty(lcOutName)
				.OutName = lcOutName
			Endif
		Endwith
		Return .t.
	Endfunc

	*===================================================================
	Protected Function AddTableDef()
		* [de USO INTERNO] agrega un elemento TableDef, retorna el puntero
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lnPos

		*-- instancia CTableDef y agrega al vector
		lnPos = This.TableDefCount+1
		This.TableDefCount = lnPos
		If Alen(This.TableDef) < lnPos  && si es necesario agranda el vector
			Dimension This.TableDef[lnPos]
		Endif
		This.TableDef[ lnPos] = CreateObject("CTableDef")
		Return This.TableDef[ lnPos]

	Endfunc

	*===================================================================
	Protected Function GetTableDef( lvRef)
		* [de USO INTERNO] busca un elemento en TableDef:
		* - por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - o por nombre
		* Retorna el puntero al elemento, o Null si no existe
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lnPos, loTableDef

		If type( "lvRef") = 'N'
			*-- recorre el vector buscando por numero
			For lnPos = 1 to This.TableDefCount
				loTableDef = This.TableDef[lnPos]
				If Type("loTableDef.Ref")='N' and loTableDef.Ref = lvRef
					Return loTableDef
				Endif
			Next
		Else
			*-- recorre el vector buscando por nombre
			For lnPos = 1 to This.TableDefCount
				loTableDef = This.TableDef[lnPos]
				If Type("loTableDef.Ref")='C' and Upper(loTableDef.Ref) == Upper(lvRef)
					Return loTableDef
				Endif
			Next
		Endif
		Return Null

	Endfunc
	*===================================================================
	Protected Function AddTableInfo()
		* [de USO INTERNO] agrega un elemento TableInfo, retorna el puntero
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lnPos

		*-- instancia CTableInfo y agrega al vector
		lnPos = This.TableInfoCount+1
		This.TableInfoCount = lnPos
		If Alen(This.TableInfo) < lnPos  && si es necesario agranda el vector
			Dimension This.TableInfo[lnPos]
		Endif
		This.TableInfo[ lnPos] = CreateObject("CTableInfo")
		Return This.TableInfo[ lnPos]

	Endfunc

	*===================================================================
	Protected Function GetTableInfo( lvRef)
		* [de USO INTERNO] busca un elemento en TableInfo:
		* - por numero: su posición, BASE 0! (numerac. única de Cursores + Rs)
		* - o por nombre
		* Retorna el puntero al elemento, o Null si no existe
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lnPos

		If type( "lvRef") = 'N'
			*-- obtiene por número
			Return Iif(lvRef >= This.TableInfoCount, NULL, This.TableInfo[lvRef+1])
		Else
			*-- recorre el vector buscando por nombre
			For lnPos = 1 to This.TableInfoCount
				If Upper(This.TableInfo[lnPos].TableName) == Upper(lvRef)
					Return This.TableInfo[lnPos]
				Endif
			Next
		Endif
		Return Null

	Endfunc

	*===================================================================
	Protected Function LoadCursor( loTableDef, loBase, llAppendRows)
		* (de USO INTERNO). Crea el cursor si no existe y le carga los datos
		* Retorna 1 si obtuvo un cursor; 0 si no lo obtuvo pero permite dejar XML,
		* o -1 si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcFormat, lcTemp, llYaCreado, llConDatos, lcAlias, ln
		Local laVec[1,5], lnLoad
		Local loTableInfo

		*-- busca (por nombre) si ya existe la tabla
		loTableInfo = This.GetTableInfo( loTableDef.NewName)
		lnLoad = 1
		llYaCreado = Not IsNull(loTableInfo)
		If not llYaCreado  && va a verificar si existe el cursor creado
			ln = Atline(Upper(loTableDef.Alias),This.AliasList)
			* solo si no está en la lista de "impugnadas"
			If ln=0 or not Upper(loTableDef.Alias) == Mline(This.AliasList,ln)
				llYaCreado = Used(loTableDef.Alias)
			Endif
		EndIf 
		lcAlias = Iif(IsNull(loTableInfo),loTableDef.Alias,loTableInfo.Alias)

		*-- preparacion
		lcFormat = loTableDef.Format
		If Empty(lcFormat) 
			This.Err.SetNew( ,"Información de Format ausente o inválida")
			Return .F.
		Endif

		*-- prepara cursor existente
		If llYaCreado
			Select (lcAlias)

			*-- procesa cursor existente, si corresponde lo vacía
			If Not llAppendRows 
				If CursorGetProp("Buffering") # 1 Then
					TableRevert(.T.)
					CursorSetProp("Buffering",1)
				EndIf 
				Zap
			EndIf
		EndIf
		
		*-- crea el cursor
		If This.IsOk and not llYaCreado Then
			*-- creacion, segun tipo de formato
			Do Case
			Case Not Empty(loTableDef.Struct)  && crea a partir de definicion fija en el Res
				lcTemp = loTableDef.Struct
		
				Create Cursor (lcAlias) (&lcTemp.) 

			Case lcFormat='DS.FOX'    && crea a partir de estructura Fox
				lcTemp = SYS(2015)
				Create Cursor (lcTemp) (field_name C(64),field_type C(1),field_len N(3), field_dec N(3), field_null L)
				If This.PoblarCursorActual( loBase, "Struct", "E")
					Dimension laVec[RECCOUNT(),5]
					Copy To Array laVec
					Create Cursor (lcAlias) From Array laVec
				Endif
				Use in (lcTemp)

			Case lcFormat $ 'DS.ADO, XD.ADO'   && crea a partir de XML ADO
				With This.GetGenXml()
					If lcFormat = 'DS.ADO'
						loBase = loBase.firstChild
					EndIf 
					If not .AdoXmlToCursor( loBase, lcAlias)
						This.Err.SetNew( -1, .cErrorMsg)
					Else
						llConDatos = .T.
						Go top
					Endif
				Endwith
				
			Otherwise
				This.Err.SetNew( 1,"Falta la información de estructura", loTableDef.NewName)
			EndCase
			
		Endif

		*-- Lee las filas
		If This.IsOk and not llConDatos Then
			Select (lcAlias)
			*-- llenado de filas, segun tipo de formato
			Do Case
			Case lcFormat = 'DS.FOX'    && data set (con Struct), formato Fox
				This.PoblarCursorActual( loBase, "Data", "E")

			Case lcFormat = 'TS.ELE'    && table set (sin Struct), basado en Elem.
				This.PoblarCursorActual( loBase, "", "E")

			Case lcFormat = 'TS.ATT'    && table set (sin Struct), basado en Atrib.
				This.PoblarCursorActual( loBase, "", "A")

			Case lcFormat = 'DS.ADO'   && XML de ADO (multiple)
				This.PoblarCursorActual( loBase.firstChild, "rs:data", "A")
				
			Case lcFormat = 'XD.ADO'   && XML de ADO (directo)
				This.PoblarCursorActual( loBase, "rs:data", "A")
				
			Case This.AllowTablesAsXml
				lnLoad = 0
				
			Otherwise
				This.Err.SetNew( ,"Formato XML inválido para cargar cursor", lcFormat)
			Endcase
		Endif

		*-- si corresponde habilita buffering
		If This.IsOk and lnLoad = 1 and This.EnableBuffering
			CursorSetProp("Buffering",5)
		EndIf 
		
		*-- Si es nuevo, agrega TableInfo al vector
		If This.IsOk and lnLoad = 1 and IsNull(loTableInfo)
			With This.AddTableInfo()
				.Type = 'C'
				.TableName = loTableDef.NewName
				.Alias = lcAlias
				.OutName = .TableName
			Endwith
		Endif

		*-- Retorna resultado
		Return Iif(This.IsOk, lnLoad, -1)

	Endfunc

	*===================================================================
	Protected Function PoblarCursorActual( loBase, lcBloque, lcFmtAE)
		* -De uso interno- Carga el bloque especificado a un cursor existente
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loNode, loN, llOk, loData

		*-- busca el bloque de partida
		loNode = Null
		If Empty(lcBloque)
			loNode = loBase
		Else
			For Each loN in loBase.childNodes
				If loN.nodeName = lcBloque
					loNode = loN
					Exit
				Endif
			Next
			loN = Null
		EndIf 
		If IsNull(loNode)
			This.Err.SetNew( -1, "Falta bloque en el XML recibido", lcBloque)
		Endif

		*-- incorpora al cursor existente
		If This.IsOk and loNode.childNodes.length > 0  && solo si hay filas
			With This.GetGenXml()
				If lcFmtAE = "A"    && XML basado en atributos
					If ':'$loNode.nodeName or This.CompatConvers 
					*  ':'$loNode.nodeName es true cuando es metodo Leer (DS.ADO)
						llOk = .ParseAdoXmlToCursorOld(loNode.childNodes)
					Else
						llOk = .ParseAdoXmlToCursor(loNode)
					EndIf 
				Else				&& XML basado en elementos
					llOk = .ParseXmlToCursor(loNode)
				Endif
				If Not llOk or .lError && error al convertir
					This.Err.SetNew( -1, .cErrorMsg)
				ELSE
					Go top
				Endif
			Endwith
		EndIf
		loNode = Null

		Return This.IsOk
	Endfunc

	*===================================================================
	Protected Function LoadRs( loTableDef, lvBase, llAppendRows)
		* (de USO INTERNO). Crea el Rs si no existe y le carga los datos
		* Retorna 1 si obtuvo un Rs; 0 si no lo obtuvo pero permite dejar XML,
		* o -1 si hubo errores (y la info en el objeto Err)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcFormat, lcTemp, llYaCreado, llConDatos, loRs, loRsDel
		Local laVec[1,5], lnLoad
		Local loTableInfo

		*-- busca (por nombre) si ya existe la tabla
		loTableInfo = This.GetTableInfo( loTableDef.NewName)
		Store Null to loRs, loRsDel
		lnLoad = 1

		*-- preparacion
		lcFormat = loTableDef.Format
		If Empty(lcFormat) 
			This.Err.SetNew( ,"Información de Format ausente o inválida")
			Return .F.
		Endif
		If llAppendRows 
			This.Err.SetNew( ,"Agregado de filas a un RS no implementada")
			Return .F.
		Endif

		*-- destruye el recordet, si existe
		If Not IsNull(loTableInfo)
			If loTableInfo.Rs.State = adStateOpen
				loTableInfo.Rs.Close
			EndIf
			loTableInfo.Rs = Null
		EndIf 

		*-- crea el cursor 
		If This.IsOk
			*-- creacion, segun el tipo de formato
			Do Case
			Case lcFormat $ 'DS.ADO,XD.ADO'   && crea a partir de XML ADO, sin updates
				This.AdoXmlToRs( Iif(type("lvBase")='C',lvBase,lvBase.xml), @loRs)
				
			Case lcFormat $ 'UP.AD2,XU.AD2'   && crea a partir de XML ADO con updastate
				This.AdoXmlUpda2ToRs(Iif(type("lvBase")='C',lvBase,lvBase.xml), @loRs, @loRsDel)
				
			Case lcFormat $ 'UP.ADO,XU.ADO'   && crea a partir de XML ADO, tipo diffgram
				This.AdoXmlUpdaToRs( Iif(type("lvBase")='C',lvBase,lvBase.xml), @loRs, @loRsDel)
				
			Case This.AllowTablesAsXml
				lnLoad = 0
				
			Otherwise
				This.Err.SetNew( ,"Formato XML inválido para cargar recordset", lcFormat)
			Endcase
		Endif


		*-- Si es nuevo, agrega TableInfo al vector
		If This.IsOk and lnLoad = 1 and IsNull(loTableInfo)
			With This.AddTableInfo()
				.Type = 'R'
				.TableName = loTableDef.NewName
				.Rs = loRs
				.RsDel = loRsDel
				.OutName = .TableName
			Endwith
		Endif

		*-- Retorna resultado
		Return Iif(This.IsOk, lnLoad, -1)

	Endfunc

	*===================================================================
	Protected Function SaveCursor( loTableInfo, lnOptions)
		* Genera el string XML de un cursor Fox
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, lcTemp, lcFormat, lcReqFormats
		Local loSB, lcRet
		Local loGenXml
		
		*-- elije formato en base a su preferencia, y el requerim. del cliente
		If This.SaveUpda
			lcReqFormats = This.ReqFormatsUpda
			lcFormat = This.SelectFormat("UP.AD2,UP.ADO,UP.SQL,XU.ADO,XU.SQL", lcReqFormats)
		Else
			lcReqFormats = This.ReqFormats
			lcFormat = This.SelectFormat("DS.FOX,DS.ADO,TS.ATT,TS.ELE,XD.ADO", lcReqFormats)
		EndIf 
		If Empty(lcFormat)
			Error "No se puede guardar un cursor en formato "+lcReqFormats
		EndIf 
		Select (loTableInfo.Alias)

		loGenXml = This.GetGenXml()
		loSB = CreateObject("cStringBuilder")
		With loSB
			*-- genera XML 
			Do Case
				Case lcFormat = "DS.FOX"    && data set (estruct.y datos) para Fox
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---
					
					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					* -- arma seccion <Struct>
					Afields(laVec)
					lcTemp = SYS(2015)
					Create CURSOR (lcTemp) (field_name C(128),field_type C(1),field_len N(3), field_dec N(3), field_null L)
					Append FROM ARRAY laVec
					* lo convierte a XML standard
					.Append(loGenXml.CreateCursorXml( "Struct"))
					If loGenXml.lError Then
						Error "Error al generar XML:" + Chr(13) + loGenXml.cErrorMsg
					EndIf
					Use in (lcTemp)
					Select (loTableInfo.Alias)
					
					* -- arma seccion <Data>
					.Append(loGenXml.CreateCursorXml( "Data"))
					If loGenXml.lError Then
						Error "Error al generar XML:" + Chr(13) + loGenXml.cErrorMsg
					EndIf
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--
					
				Case lcFormat = "TS.ELE"  && campos como elementos
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append(loGenXml.CreateCursorXml( loTableInfo.OutName))
					If loGenXml.lError Then
						Error "Error al generar XML:" + Chr(13) + loGenXml.cErrorMsg
					EndIf

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "TS.ATT"  && campos como atributos
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(loGenXml.CursorToAdoXmlRows())
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					If loGenXml.lError Then
						Error "Error al generar XML:" + Chr(13) + loGenXml.cErrorMsg
					EndIf

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "DS.ADO"  && ADO XML dentro de un resource (datos)
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(loGenXml.CursorToAdoXml())
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "UP.AD2"  && ADO XML dentro de un resource (datos+updastate)
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(loGenXml.CursorToAdoXmlUpda2(BitAnd(lnOptions, reSaveOptIncludeNoMod) # 0))
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "UP.ADO"  && ADO XML dentro de un resource (updagram)
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(loGenXml.CursorToAdoXmlUpda(BitAnd(lnOptions, reSaveOptIncludeNoMod) # 0))
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "XD.ADO"  && ADO XML solamente (datos)
					*-- Sin Pre y Post
					.Append(loGenXml.CursorToAdoXml())

				Case lcFormat = "XU.ADO"  && ADO XML solamente (updategram)
					*-- Sin Pre y Post
					.Append(loGenXml.CursorToAdoXmlUpda(BitAnd(lnOptions, reSaveOptIncludeNoMod) # 0))

				Case lcFormat = "UP.SQL"    && updategram (SQL) dentro de un resource
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*---

					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(loGenXml.XMLUpdategram())
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "XU.SQL"    && updategram (SQL) solamente
					*-- Sin Pre y Post
					.Append(loGenXml.XMLUpdategram())
					
			EndCase
			
			lcRet = .GetString()
		EndWith
		loGenXml = Null
		loSB = Null

		*-- retorna el resultado
		Go Top In (loTableInfo.Alias)
		
		Return lcRet
	EndFunc

	*===================================================================
	Protected Function SaveRs( loTableInfo, lnOptions)
		* Genera el string XML de un Recordset ADO
		* MANEJO DE ERROR: no debe fallar (Raise Error).
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, lcTemp, lcFormat, lcReqFormats
		Local loXmlDom as MSXML2.DOMDocument30
		Local loElem as MSXML2.IXMLDOMElement
		Local ln1, ln2
		Local loSB
		Local loGenXml

		*-- valida el RS recibido
		If Vartype(loTableInfo.Rs)#'O' 
			Error "Recordset inexistente para guardar: "+loTableInfo.OutName
		Else
			If Vartype(loTableInfo.Rs.Properties)#'O'
				Error "Recordset inválido para guardar: "+loTableInfo.OutName
			EndIf 
		EndIf 
		
		*-- elije formato en base a su preferencia, y el requerim. del cliente
		If This.SaveUpda
			lcReqFormats = This.ReqFormatsUpda
			lcFormat = This.SelectFormat("UP.ADO,XU.ADO", lcReqFormats)
		Else
			lcReqFormats = This.ReqFormats
			lcFormat = This.SelectFormat("DS.ADO,TS.ATT,TS.ELE,XD.ADO", lcReqFormats)
		EndIf 
		If Empty(lcFormat)
			Error "No se puede guardar un recordset en formato "+lcReqFormats
		EndIf 

		loGenXml = This.GetGenXml()
		loSB = CreateObject("cStringBuilder")
		With loSB
			*-- genera XML 
			Do Case
				Case lcFormat $ "DS.ADO,UP.ADO"  && ADO XML dentro de un resource multitabla
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*--
					
					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(This.RsAdoSaveAsXmlStr(loTableInfo.Rs))
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat $ "XD.ADO,XU.ADO"  && ADO XML solamente
					*-- Sin Pre y Post
					.Append(This.RsAdoSaveAsXmlStr(loTableInfo.Rs))

				Case lcFormat = "TS.ATT"  && campos como atributos
					lcXml = This.RsAdoSaveAsXmlStr(loTableInfo.Rs)
					ln1 = At('<rs:data>', lcXml)
					ln2 = Rat('</rs:data>', lcXml)
					If ln1 = 0 or ln2 = 0 Then
						Error "Error al generar XML:" + Chr(13) + "Falta bloque <rs:data>"
					EndIf
					ln1 = ln1 + Len('<rs:data>')

					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*--
					
					.Append("<")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))
					.Append(Strtran(Substr(lcXml, ln1, ln2 - ln1), "z:row", "row"))
					.Append("</")
					.Append(loTableInfo.OutName)
					.Append(">")
					.Append(Chr(13))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--

				Case lcFormat = "TS.ELE"  && campos como elementos
					*-- Pre
					.Append("<Tables Format='")
					.Append(lcFormat)
					.Append("'>")
					.Append(Chr(13))
					*--
					
					.Append(loGenXml.RsToXmlElem(loTableInfo.Rs, loTableInfo.OutName))

					*-- Post
					.Append("</Tables>")
					.Append(Chr(13))
					*--
			EndCase

			lcXml = .GetString()
		EndWith
		loGenXml = Null
		loSB = Null

		*-- retorna el resultado
		Return 	lcXml
	EndFunc

	*===================================================================
	Protected Function GetGenXml( lvRef)
		* [de USO INTERNO] retorna un objeto de clase CGenXml
		* (lo crea o usa uno existente)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If IsNull(This.GenXml)
			This.GenXml = CreateObject("CGenXml")
		Endif
		Return This.GenXml
	Endfunc

	*===================================================================
	Protected Function RsAdoSaveAsXmlStr( loRs as ADODB.Recordset)
		* [de USO INTERNO] Salva RS ADO como string XML
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml
		Local loXmlDom as MSXML2.DOMDocument30
		Local loStm as ADODB.Stream
		Local loSB

		*-- si tiene columnas ocultas, guarda el Rs como XMLDOM y las quita
		If type('loRs.Properties("Hidden Columns")')='O';
				and loRs.Properties("Hidden Columns").Value > 0 
			loXmlDom = This.RsAdoSaveAsXmlDom(loRs)
			lcXml = loXmlDom.xml
			loXmlDom = null

		*-- en caso contrario, guarda el Rs como Stream (más rápido)
		Else
			loStm = CreateObject("ADODB.Stream")
			loStm.Open()
			loRs.Save( loStm, adPersistXML)

			lcXml = Space(0)
			With loStm 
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
				.Close
			EndWith
			loStm = Null
		EndIf 
		
		Return lcXml
	Endfunc

	*===================================================================
	Protected Function RsAdoSaveAsXmlDom( loRs)
		* [de USO INTERNO] Salva RS ADO a un XMLDOM
		* 				   Si hay fields "rs:hidden" (primary key, etc) los quita
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loXmlDom as MSXML2.DOMDocument30
		Local loNode as MSXML2.IXMLDOMNode
		Local loSele as MSXML2.IXMLDOMSelection
		Local loSele2 as MSXML2.IXMLDOMSelection

		loXmlDom = CreateObjectXmlDom()
		loRs.Save( loXmlDom, adPersistXML)
		*--- selecciona, en s:Schema, todas las columnas "hidden"
		loSele = loXmlDom.selectNodes("xml/s:Schema/s:ElementType/s:AttributeType[@rs:hidden='true']")
		If loSele.length > 0
			*--- para cada columna "hidden"
			For each loNode in loSele
				*--- selecciona ese atributo en todas las rows de rs:data y lo quita
				loSele2 = loXmlDom.selectNodes("xml/rs:data//z:row/@"+loNode.getAttribute("name"))
				loSele2.removeAll()
			Next
			loSele2 = Null
			loNode = Null
			*-- finalmente quita del Schema las columnas "hidden"
			loSele.removeAll()
		EndIf 
		loSele = null 
		Return loXmlDom
	Endfunc

	*===================================================================
	Protected Function AdoXmlToRs( lcXml, loRs)
		* [de USO INTERNO] Genera RS ADO a partir de string XML, sin updates
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loStm

		*-- transforma a Stream y abre Rs "normal"
		loStm = CreateObject("ADODB.Stream")
		loStm.Open()
		loStm.WriteText( lcXml)
		loStm.Position = 0
		loRs = CreateObject("ADODB.Recordset")		
		With loRs
			.CursorType = adOpenForwardOnly
			.LockType = adLockBatchOptimistic
			.CursorLocation = adUseClient
			.CacheSize = 200
			.Open(loStm, , , adLockBatchOptimistic)
			If .RecordCount > 0
				.MoveFirst
			EndIf
		EndWith
		loStm.Close
		loStm = Null
		Return loRs
	Endfunc

	*===================================================================
	Protected Function AdoXmlUpdaToRs( lcXml, loRs as ADODB.Recordset, loRsDel)
		* [de USO INTERNO] Genera RS ADO a partir de string XML, tipo diffgram
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loStm, llSeparateRsDel, lcXml2, lnFields
		Local lnPosDel1, lnPosDat1
		Local lnPosDel2, lnPosDat2

		lcXml2 = lcXml
*!*			*-- agrega campo updastate al schema
*!*			lnFields = 4
*!*			lcXml2 = Strtran(lcXml2,"<s:extends","<s:attribute type='updastate'/><s:extends")
*!*			lcXml2 = Strtran(lcXml2,"</s:Schema","<s:AttributeType Name='updastate' rs:Number='" + Trans(lnFields+1) + "' rs:writeunknown='true'>"+;
*!*						"<s:DataType dt:Type='string' dt:MaxLength='1' rs:fixedlength='true'" + ;
*!*						" rs:maybenull='true'/></s:AttributeType></s:Schema")
		
		*-- si requiere regs. eliminados por separado, verif. si hay
		If This.SeparateRsDel
			lnPosDel1 = At("<rs:delete>", lcXml2)
			lnPosDel2 = At("</rs:delete>", lcXml2)
			lnPosDat1 = At("<rs:data>", lcXml2)
			lnPosDat2 = At("</rs:data>", lcXml2)
			llSeparateRsDel = lnPosDat1 > 0;
				and lnPosDel1 > lnPosDat1;
				and lnPosDel2 > lnPosDel1;
				and lnPosDat2 > lnPosDel2
		Else
			llSeparateRsDel = .F.
		EndIf 
		
		*-- si no hay (o no requiere) RS de regs. deleteados, sigue con proceso normal
		If not llSeparateRsDel
			This.AdoXmlToRs( lcXml2, @loRs)
*!*				This.SetUpdastate( loRs, Null)
			Return loRs
		Endif
		
		*-- transforma a Stream y abre Rs "normal"
		loStm = CreateObject("ADODB.Stream")
		loStm.Open()
		loStm.WriteText( Left(lcXml2, lnPosDel1-1))
		loStm.WriteText( Subs(lcXml2, lnPosDel2+12))
		loStm.Position = 0
		loRs = CreateObject("ADODB.Recordset")		
		With loRs
			.CursorType = adOpenForwardOnly
			.LockType = adLockBatchOptimistic
			.CursorLocation = adUseClient
			.CacheSize = 200
			.Open(loStm, , , adLockBatchOptimistic)
			If .RecordCount > 0 
				.MoveFirst
			EndIf
		EndWith
*!*			This.SetUpdastate( loRs, Null)
		loStm.Close
		
		*-- transforma a Stream y abre Rs "deleted"
		loStm = CreateObject("ADODB.Stream")
		loStm.Open()
		loStm.WriteText( Left(lcXml2, lnPosDat1+9-1))
		loStm.WriteText( Subs(lcXml2, lnPosDel1+11, lnPosDel2-(lnPosDel1+11)))
		loStm.WriteText( Subs(lcXml2, lnPosDat2))
		loStm.Position = 0
		loRsDel = CreateObject("ADODB.Recordset")		
		With loRsDel
			.CursorType = adOpenForwardOnly
			.LockType = adLockBatchOptimistic
			.CursorLocation = adUseClient
			.CacheSize = 200
			.Open(loStm, , , adLockBatchOptimistic)
			If .RecordCount > 0
				.MoveFirst
			EndIf
		EndWith
*!*			This.SetUpdastate( loRsDel, 'D')

		loStm.Close
		
		loStm = Null
		Return loRs
	Endfunc

	*===================================================================
	Protected Function AdoXmlUpda2ToRs( lcXml, loRs, loRsDel)
		* [de USO INTERNO] Genera RS ADO a partir de string XML, con updastate
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local llSeparateRsDel

		*-- primero convierte normalmente a un recordset
		This.AdoXmlToRs( lcXml, @loRs)
		
		*-- si existen regs. deleteados, y debe separarlos, lo hace
		If This.SeparateRsDel
			loRs.Filter = "updastate='D'"
			If not loRs.EOF
				*-- elimina registros con marca D
				Do while not loRs.EOF
					loRs.Delete
					loRs.Update
					loRs.MoveNext
				EndDo
				loRs.Filter = ""
			
				*-- carga otro recordset, elimina los restantes
				This.AdoXmlToRs( lcXml, @loRsDel)
				loRsDel.Filter = "updastate<>'D'"
				Do while not loRsDel.EOF
					loRsDel.Delete
					loRsDel.Update
					loRsDel.MoveNext
				EndDo
				loRsDel.Filter = ""
			EndIf 
		EndIf 
		
	Endfunc

	*===================================================================
	Protected Function SetUpdastate( loRs, lcValue)
		* Asigna campo Updastate
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If loRs.RecordCount > 0 
			loRs.MoveFirst
			DO while not loRs.EOF
				loRs.Fields("updastate").Value = Nvl(lcValue,;
					Iif(loRs.EditMode=adEditNone,'N',;
					Iif(loRs.EditMode=adEditAdd,'I',;
					Iif(loRs.EditMode=adEditInProgress,'U','D'))))
				loRs.MoveNext
			ENDDO
			loRs.MoveFirst
		EndIf 
	Endfunc

	*===================================================================
	Function Compress(lcString)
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
		
		Declare integer compress in (lcDll) as ZLibCompress;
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
		If ln#0
			This.Err.SetNew(ln,"Error "+Transform(ln)+" al comprimir")
			Return Null
		EndIf 

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append(Chr(254))
			.Append(BinToC(lnSize,4))
			.Append(Left(pcReturn, pnRetLen))
			lcRet = .GetString()
		EndWith
		loSB = Null

		Return lcRet
	EndFunc 

	*===================================================================
	Function Uncompress( lcString)
		* Descomprime un string invocando a ZLIB (ver http://www.gzip.org/zlib/ )
		* Requiere tener disponible ZLIB32.DLL
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln, lnSize, lcDll, loErr
		Private pcReturn, pnRetLen, pcSource  && para pasarlos a Err.Eval
		Local lnAuxSize, loSB

		*-- preparación
		This.Err.Reset
		loErr = CreateObject("Err")
		If Asc(lcString) # 254
			This.Err.SetNew(, "Formato erróneo de datos a descomprimir")
			Return Null
		EndIf 
		lcDll = "ZLIB32.DLL"
		
		Declare integer uncompress in (lcDll) as ZLibUncompress;
			string @ Dest, long @ DestLen, ;
			string @ Src, long SrcLen
	
		*-- realiza la compresion y valida errores
		pnRetLen = CToBin(Substr(lcString,2,4))  && obtiene longitud original
		pnRetLen = pnRetLen + 512  && espacio extra
		pcSource = Substr(lcString,6)
		
		*-- Controlo que no supere 16777184 para que no de el error String is too long to fit
		lnAuxSize = pnRetLen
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

		ln = loErr.Eval("ZLibUncompress( @pcReturn, @pnRetLen, @pcSource, Len(pcSource))")
		If loErr.Value # 0
			This.Err.SetNew(ln,"Error al descomprimir: ZLIB32.DLL")
			Return Null
		EndIf 
		If ln#0
			This.Err.SetNew(ln,"Error "+Transform(ln)+" al descomprimir")
			Return Null
		EndIf 
		Return Left(pcReturn, pnRetLen)
	Endfunc

Enddefine

*************************************************************************
Define Class CTableDef as Custom
	* Predefinición de cada "tabla" a cargar (Cursor o Rs)
	* Una vez cargada la tabla (o no, si Type='X') lo que vale es TableInfo
	*************************************************************************
	Ref = 0				&& numero o nombre de tabla en el XML a cargar
	Type = ""    		&& convertir a 'C'ursor, 'R's, o dejar en el 'X'ml
						&& (tiene prioridad sobre el DefaultTableType del Res)
	NewName = ""		&& cambiar el nombre que trae por éste
	Format = ""			&& si no viene con formato documentado usar éste
	Alias = ""			&& solo para cursor Fox: cambiar el alias por éste
	Struct = ""  		&& solo para cursor; ej "Id N, Nom C(30)"
	Order = ""   		&& expresion para ordenar
Enddefine

*************************************************************************
Define Class CTableInfo as Custom
	* Informacion de cada "tabla" (Cursor o Rs) en un resource
	*************************************************************************
	TableName = ""		&& nombre de la tabla en el XML
	Type = ""    		&& 'C'ursor o 'R's   (nunca 'X')
	Rs = NULL			&& solo si es Rs ADO: objeto recordset abierto
	RsDel = NULL		&& solo si es Rs ADO (corresp. a registros deleteados)
	Alias = ""			&& solo si es cursor Fox: alias del cursor abierto
	OutName = ""		&& para Save: nombre de la tabla en el XML
Enddefine

*************************************************************************
*============================================================
Define Class ResMenuAppLista as CRes
	DefaultMethod = "LeerXAplicacion"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Menu", "IdAccion I, IdPrecede I, Nombre C(30),Descrip C(254), Tooltip C(254), Formulario C(254), Target C(50), Orden I, IdMenu C(3), Imagen C(254)")
	EndProc 
EndDefine 
