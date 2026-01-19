* Clase: cGenXml
* Conversor entre texto XML y cursores / objetos

#Include "Generalsha\libs\wconnect.h"

Define Class cGenXml AS Custom

	HelpContextID = 24
	*-- Internal buffer that is used to hold XML text. If a document is to be parsed (simple) body will hold the full document including the header.
	cbody = ""
	*-- The default XML document header. By default this is just the plain XML header without DTD. Used only when creating a document - not set when writing. You may add additional headers to the default or overwrite it .
	cxmlheader = ([<?xml version="1.0"?>] + CHR(13)+CHR(10))
	*-- List of properties that are not included in the XML document. This property is preset to strip out most VFP properties used for Custom objects. You can add to this property to filter out additional properties. Lower case values separated by commas.
	cpropertyexclusionlist = "Set in Init"
	*-- Flag describes if header was output already
	lxmlheadersent = .F.
	*-- Flag that specifies whether CursorToXML creates a DTD for the data definition. The DTD can be used to recreate a table on the other end of an XML connection.
	lcreatedatastructure = .F.
	*-- The XML DTD for the document. This property is empty by default and is prepended to any XML that's output.
	cdtd = ""
	*-- Last Error message
	cerrormsg = ""
	*-- By default all types are generated using XML types which can be converted to Fox types and back. If you use Fox on both ends of the connection exclusively you can set this flag to .T. to allow the use of native Fox types.
	lusefoxtypes = .F.
	*-- Flag to determine whether objects are expanded into XML.
	lrecurseobjects = .F.
	*-- The class that is used to create a new object with XMLToObject. The default is wwLight which hides all but a few properties of custom. If you want other object properties specify that class here and make sure the class is available.
	cobjectclass = "wwLight"
	*-- The name of the Root document tag.
	cdocrootname = "xdoc"
	*-- MS XMLDom reference used by LoadXML.
	oxml = .NULL.
	*-- Holds error flag after a failed method call.
	lerror = .F.
	*-- Version number of the class.
	cversion = 3.51
	*-- If an element is 'empty' no value is written.
	lskipemptyelements = .F.
	*-- Strips the 1 character type prefix from object properties when generating output XML from objects.
	lstriptypeprefix = .F.
	*-- ODBC/OleDB connect string used to connect to a remote data source.
	csqlconnectstring = ""
	*-- 0 - none, 1 - Schema, 2 - DTD
	ncreatedatastructure = 0
	*-- Name of the schema to embed
	cschemaname = "Schema"
	*-- Url to an external or internal schema
	cschemaurl = ""
	*-- String used as the header for the XSL node in the output
	cxslheader = ([<xsl:stylesheet xmlns:xsl="http://www.w3.org/TR/WD-xsl">] + CHR(13) + CHR(10))
	headerbgcolor = "Yellow"
	tablebgcolor = "White"
	Name = "CGenXml"

	*-- This flag is specific to importing object properties from XML. If .t. objects are parsed using Fox code instead of the XML parser. NOTE: This will only work if you actually supply an object reference, not if the object is to be created from the DTD.
	luseparserforobjectimport = .F.

	*-- Determines whether a SQL connection is to be kept alive internally
	lsqlpersistconnection = .F.

	*==============================================================================================
	*-- Converts a live reference of an object to XML. All variables are converted to text and stored. Optionally can walk nested objects.
	*==============================================================================================
	Procedure objecttoxml
		Lparameter loObject, lcName, lnIndent, llNoHeader
		Local lnF, lnCount, lcOutput, lcField, lcType, lvValue, lcSchemaurl
		Local ARRAY laFields[1]

		This.lerror = .F.
		This.cerrormsg = ""

		If EMPTY(lnIndent)
			lnIndent=0
		Endif

		If EMPTY(lcName)
			If TYPE("loObject.Class") # "U"
				lcName = LOWER(loObject.CLASS)
			Else
				lcName = "class"
			Endif
		Endif

		*** Check if we need to add the XML header
		If !llNoHeader
			*** Standard header or the one you've set!
			lcOutput = THIS.cxmlheader
		Else
			lcOutput = ""
		Endif

		If ISNULL(loObject)
			Return lcOutput + "<"+lcName+">NULL</"+lcName+">" +CRLF + "</" + THIS.cdocrootname + ">"
		Endif

		*** Backwards compatibility
		If THIS.lcreatedatastructure
			This.ncreatedatastructure = 2
		Endif

		Do CASE
			*** DTD code
		Case THIS.ncreatedatastructure = 2
			lcOutput = lcOutput +  ;
				"<!DOCTYPE " + THIS.cdocrootname + " [" + CRLF + ;
				"<!ELEMENT " + THIS.cdocrootname + " (" + lcName + ")>" + CRLF + ;
				THIS.CreateObjectStructureDTD(loObject,lcName) + CRLF + ;
				"]>" + CRLF + ;
				"<" + THIS.cdocrootname + ">" + CRLF
			*** Schema Code
		Case THIS.ncreatedatastructure = 1
			lcOutput =  lcOutput +  "<" + THIS.cdocrootname + ">" + CRLF + ;
				THIS.createobjectstructureschema(loObject,lcName,THIS.cschemaname)
		Otherwise
			*** No Data structure
			lcOutput = lcOutput +  "<" + THIS.cdocrootname + ">" + CRLF
		Endcase

		If THIS.ncreatedatastructure = 1
			*** Generating embedded schema - make sure name and link match
			lcSchemaurl = "#" + THIS.cschemaname
		Else
			*** Otherwise use the external schema specified
			lcSchemaurl = THIS.cschemaurl
		Endif

		This.cbody = lcOutput + THIS.CreateObjectXML(loObject,lcName,lnIndent + 1, lcSchemaurl) +  ;
			"</" + THIS.cdocrootname + ">" + CRLF

		Return This.cbody
	EndProc
	*==============================================================================================

	*==============================================================================================
	*-- Assumes the XML document is a simple single 'record' object. In this case native code extracts the value of an XML item. Note: Only a single entry should exist.
	*==============================================================================================
	Procedure getobjvar
		Lparameter lcItem, lcXMLDoc
		Local lcValue
		If EMPTY(lcXMLDoc)
			lcValue = Extract(THIS.cbody,"<"+lcItem+">","</"+lcItem+">")
		Else
			lcValue =  Extract(@lcXMLDoc,"<"+lcItem+">","</"+lcItem+">")
		Endif

		If AT("<![CDATA[",lcValue) > 0
			lcValue = Extract(lcValue,"<![CDATA[","]]>")
		Endif

		Return lcValue
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Converts a cursor into an XML representation.
	*==============================================================================================
	Procedure cursortoxml
		Lparameter lcName, lcRowName, lnIndent, llNoHeader
		Local lcOutput, lcSchemaUrl

		This.lerror = .F.
		This.cerrormsg = ""

		If !llNoHeader
			lcOutput = THIS.cxmlheader
		Else
			lcOutput = ""
		Endif

		If EMPTY(lcName)
			lcName = LOWER(ALIAS())
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lnIndent)
			lnIndent = 0
		Endif


		If THIS.lcreatedatastructure
			This.ncreatedatastructure = 2
		Endif

		Do CASE
		Case THIS.ncreatedatastructure = 0
			lcOutput = lcOutput + REPLICATE(CHR(9) , lnIndent) + "<" + THIS.cdocrootname + ">" + CRLF
		Case THIS.ncreatedatastructure = 1  && Schema
			lcOutput = lcOutput + "<" + THIS.cdocrootname + ">" + CRLF + ;
				THIS.createdatastructureschema(lcName,lcRowName,,THIS.cschemaname)

		Case THIS.ncreatedatastructure = 2  && DTD
			lcOutput = lcOutput + ;
				"<!DOCTYPE " + THIS.cdocrootname + " [" + CRLF + ;
				"<!ELEMENT " + THIS.cdocrootname + " (" + lcName + ")>" + CRLF + ;
				THIS.CreateDataStructureDTD(lcName, lcRowName) + CRLF + ;
				"]>" + CRLF + CRLF

			lcOutput = lcOutput + REPLICATE(CHR(9), lnIndent) + "<" + THIS.cdocrootname + ">" + CRLF
		Endcase

		*** Add a Schema link
		lcSchemaurl = ""
		If THIS.ncreatedatastructure = 1
			lcSchemaurl = "#" + THIS.cschemaname
		Else
			lcSchemaurl = THIS.cschemaurl
		Endif

		lcOutput = lcOutput + THIS.CreateCursorXML(lcName, lcRowName, lnIndent,lcSchemaurl)


		Return lcOutput + CRLF +;
			REPLICATE(CHR(9) , lnIndent) + "</" + THIS.cdocrootname + ">" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Converts an XML document created with CursorToXML back into a cursor.
	*==============================================================================================
	Procedure xmltocursor
		Lparameter lvXML, lcAlias, lnTableRootLevel
		Local loXML, lnF, lnSize, lcCreate, loCursor, loData
		Local loDocRoot

		This.lerror = .F.
		This.cerrormsg = ""

		If  VARTYPE(lvXML) = "C"
			If EMPTY(lvXML)
				This.cerrormsg = "No XML input passed."
				Return .F.
			Endif

			*** Stupid ass parser can't differentiate UTF-8 from ASCII
			*** Note: Parser will properly encode ASCII/ANSI doc without
			***       the header.
			lvXML = STRTRAN(lvXML,[encoding="UTF-8"],"")
		Else
			If TYPE("lvXML.Async") # "L"
				This.cerrormsg = "No XML input passed."
				Return .F.
			Endif
		Endif

		If EMPTY(lcAlias)
			lcAlias = "__CGenXml"
		Endif

		If VARTYPE(lvXML) # "O"
			loXML = CreateObjectXmlDom()
			loXML.LoadXML( lvXML )
		Else
			*** Input object must be IE 5 XML object
			loXML = lvXML
		Endif

		*** Required to preserve leading spaces
		loXML.PreserveWhiteSpace = .T.

		*** Check for parsing error
		If !EMPTY(loXML.ParseError.reason)
			This.cerrormsg = loXML.ParseError.reason + CRLF + ;
				"Line: " + TRANSFORM(loXML.ParseError.LINE) + CRLF +;
				loXML.ParseError.SrcText
			Return .F.
		Endif

		*** get the root element node
		loDocRoot = loXML.DocumentElement
		If ISNULL(loDocRoot)
			This.cerrormsg = "Invalid XML Doc root. Data must be in child of document root."
			Return .F.
		Endif

		If !EMPTY(lnTableRootLevel)
			*** Level 1 is Docroot
			loCursor = loDocRoot
			For lnF=2 TO lnTableRootLevel
				loCursor = loCursor.ChildNodes(0)
				If ISNULL(loCursor)
					This.cerrormsg = "Invalid XML Structure"
					Return .F.
				Endif

				*** Handle Schemas - schema is embedded and thus is an XML node/fragment
				*** that we need to skip over
				If loCursor.NodeName = "Schema"
					loCursor = loCursor.nextSibling
				Endif
			Endfor
		Else
			loCursor = loDocRoot.ChildNodes(0)
			If ISNULL(loCursor)
				This.cerrormsg = "Invalid XML Structure"
				Return .F.
			Endif

			*** Handle Schemas - schema is embedded and thus is an XML node/fragment
			*** that we need to skip over
			If loCursor.NodeName = "Schema"
				loCursor = loCursor.nextSibling
			Endif
		Endif

		If !USED(lcAlias)
			*** Assume <?xml..><root><schema>*<table>*<row><columns>
			If !THIS.BuildCursorFromXML(loCursor,lcAlias)
				Return .F.
			Endif
		Else
			Sele (lcAlias)
		Endif

		*** Now append the data from the XML
		*** Assume <?xml..><root><schema>*<table>*<row><columns>
		Return THIS.ParseXMLToCursor(loCursor)
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates a data DTD into THIS.cDTD property. This property contains the structure of a CursorToXML table.
	*==============================================================================================
	Procedure createdatastructurexml
		Lparameter lcName, lnIndent
		Local lcOutput, lnF, lcRow
		Local lnFields

		If EMPTY(lnIndent)
			lnIndent = 0
		Endif

		lcOutput = ""

		lnFields = AFIELDS(laFields)
		For lnF=1 to lnFields
			lcRow = ""
			lcRow = lcRow + ;
				REPLICATE(CHR(9),lnIndent+1) + "<field" +  ;
				[ name="] + lower(laFields[lnF,1]) + ["] + ;
				[ type="] + THIS.FoxTypeToXMLType(laFields[lnF,2]) + ["]  + ;
				[ size="] + TRANSF(laFields[lnF,3]) + ["]

			If !EMPTY(laFields[lnF,4])
				lcRow = lcRow +  [ precision="] + TRANSF(laFields[lnF,4]) + ["]
			Endif
			lcOutput = lcOutput + lcRow +;
				"/>" + CRLF
		Endfor

		Return  REPLICATE(CHR(9),lnIndent) + "<datastructure" + ;
			IIF(!EMPTY(lcName),[ Name="]+  lcName + ["],"")+">" + CRLF + ;
			lcOutput + ;
			REPLICATE(CHR(9),lnIndent) + "</datastructure>" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure CreateCursorXML
		LParameter lcName, lcRowName, lnIndent, lcSchema
		Local lcOutput, lnFields, lnF, lvValue, lcValue, lcFieldName, lcFieldType
		Local lcOldCentury, lcTime, lnOldHours, lcOldDate, lcOldMark
		Local loSB

		If EMPTY(lcName)
			lcName = LOWER( ALIAS() )
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lnIndent)
			lnIndent = 0
		Endif
		If EMPTY(lcSchema)
			lcSchema = ""
		Endif

		lcOldDate = SET("DATE")
		lnOldHours = SET("HOURS")
		lcOldCentury = SET("CENTURY")
		lcOldMark = SET("MARK")

		Set HOURS TO 24
		Set DATE TO YMD
		Set CENTURY ON
		Set MARK TO "-"

		lnFields = AFIELDS(laFieldList)

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append(REPLICATE(CHR(9),lnIndent))
			.Append([<])
			.Append(lcName)
			.Append(IIF(!EMPTY(lcSchema),[ xmlns="lnF-schema:] + lcSchema  + ["],[]))
			.Append([>])
			.Append(CRLF)

			*** Now loop through table
			Scan
				*** Build a Field String
				lcValue=""

				.Append(REPLICATE(CHR(9),lnIndent + 1))
				.Append("<")
				.Append(lcRowName)
				.Append(">")
				.Append(CRLF)

				For lnF=1 TO lnFields
					lcFieldName=LOWER(laFieldList[lnF,1])
					lcFieldType=laFieldList[lnF,2]

					lvValue=EVAL(lcFieldName)

					Do CASE
					Case ISNULL(lvValue)
						lcValue="NULL"
					Case lcFieldType = "C" OR lcFieldType = "M"
						If EMPTY(lvValue)
							.Append(REPLICATE(CHR(9),lnIndent + 2))
							.Append("<")
							.Append(lcFieldName)
							.Append("/>")
							.Append(CRLF)
							Loop
						Else
							If "&" $ lvValue
								lvValue = STRTRAN(TRIM(lvValue),"&","&amp;")
							Endif
							If  ">" $ lvValue
								lvValue = STRTRAN(lvValue,">","&gt;")
							Endif
							If "<" $ lvValue
								lvValue = STRTRAN(lvValue, "<", "&lt;")
							Endif

							.Append(REPLICATE(CHR(9),lnIndent + 2))
							.Append("<")
							.Append(lcFieldName)
							.Append(">")
							.Append(TRIM(lvValue))
							.Append("</")
							.Append(lcFieldName)
							.Append(">")
							.Append(CRLF)

							Loop
						Endif

					Case lcFieldType="L"
						If THIS.lusefoxtypes
							lcValue=IIF(lvValue,".T.",".F.")
						Else
							lcValue=IIF(lvValue,"1","0")
						Endif
					Case lcFieldType = "D"
						lcValue = DTOC(lvValue)
					Case lcFieldType = "T"

						If !EMPTY(lvValue)
							lcValue = STRTRAN(TTOC(lvValue)," ","T")
						Else
							.Append(REPLICATE(CHR(9),lnIndent + 2))
							.Append("<")
							.Append(lcFieldName)
							.Append("/>")
							.Append(CRLF)
							Loop
						Endif

					Case lcFieldType = "G"
						Loop  &&& General fields are not supported
					Case lcFieldType = "Y"
						lcValue = LTRIM(TRANSFORM(lvValue,""))
					Otherwise
						lcValue = TRANSFORM(lvValue)
					Endcase

					.Append(REPLICATE(CHR(9),lnIndent + 2))
					.Append("<")
					.Append(lcFieldName)
					.Append(">")
					.Append(lcValue)
					.Append("</")
					.Append(lcFieldName)
					.Append(">")
					.Append(CRLF)

				Endfor && lnF=1 TO lnFields

				.Append(REPLICATE(CHR(9),lnIndent + 1))
				.Append("</")
				.Append(lcRowName)
				.Append(">")
				.Append(CRLF)
			Endscan

			Set DATE TO &lcOldDate
			Set HOURS TO lnOldHours
			Set CENTURY &lcOldCentury
			Set MARK TO (lcOldMark)

			.Append(REPLICATE(CHR(9),lnIndent))
			.Append("</")
			.Append(lcName)
			.Append(">")
			.Append(CRLF)

			lcOutput = .GetString()
		EndWith
		loSB = Null

		Return lcOutput
	EndProc
	*==============================================================================================

	*==============================================================================================
	*-- Creates XML for  the type interface about the object data.
	*==============================================================================================
	Procedure createobjectstructurexml
		Lparameter loObject, lcName, lnIndent
		Local lnPropCount, lnF, lcProperty, lcOutput


		If EMPTY(lcName)
			If VARTYPE(loObject.CLASS) = "C"
				lcName = loObject.CLASS
			Else
				lcName = "object"
			Endif
		Endif
		If EMPTY(lnIndent)
			lnIndent = 0
		Endif

		lcOutput = ""
		lnPropCount = AMEMBERS(laProperties,loObject)
		For lnF = 1 TO lnPropCount
			lcProperty = lower(laProperties[lnF])
			If  "'" + lcProperty + "," $ "," + THIS.cpropertyexclusionlist + ","
				Loop
			Endif
			lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent+1) + ;
				[<property name="] + lcProperty + [" type="] + ;
				THIS.FoxTypeToXMLType(TYPE("loObject." + lcProperty)) + ["/>] + CRLF
		Endfor

		Return REPLICATE(CHR(9),lnIndent) + [<objectstructure name="] + lcName + [">] + CRLF +;
			lcOutput + ;
			REPLICATE(CHR(9),lnIndent) + [</objectstructure>] + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an object from an XML structure.
	*==============================================================================================
	Procedure xmltoobject
		Lparameter lvXML, loObject
		Local loXML
		Local loDocRoot

		This.lerror = .F.
		This.cerrormsg = ""

		If NOT INLIST(VARTYPE(lvXML),"O","C")
			This.lerror = .T.
			This.cerrormsg = "No XML input passed."
			Return .NULL.
		Endif

		If VARTYPE(lvXML) # "O"
			loXML = CreateObjectXmlDom()
			loXML.LoadXML( lvXML )
		Else
			*** Input object must be IE 5 XML object
			loXML = lvXML
		Endif

		*** Check for parsing error
		If !EMPTY(loXML.ParseError.reason)
			This.lerror = .T.
			This.cerrormsg = loXML.ParseError.reason + CRLF + ;
				"Line: " + TRANSFORM(loXML.ParseError.Line) + CRLF +;
				loXML.ParseError.SrcText
			Return .NULL.
		Endif

		*** Make sure spaces are returned properly
		loXML.PreserveWhiteSpace = .T.

		*** get the Document root element node - <objects>
		*loXMLObjects = loXML.ChildNodes(1)

		*** get the root element node
		loDocRoot = loXML.DocumentElement
		If ISNULL(loDocRoot)
			This.lerror = .T.
			This.cerrormsg = "Invalid data root. Data must be in child of document root."
			Return .F.
		Endif

		If VARTYPE(loObject) # "O"
			loObject = THIS.BuildObjectFromXML(loDocRoot.ChildNodes(0))
		Endif

		Return THIS.ParseXMLToObject( loDocRoot.ChildNodes(0),loObject )
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Changes FoxPro types to XML types
	*==============================================================================================
	Procedure foxtypetoxmltype
		Lparameter lcFoxType
		Local lcType

		If THIS.lusefoxtypes
			Return lcFoxType
		Endif

		Do CASE
		Case lcFoxType = "C"
			lcType = "string"
		Case lcFoxType = "M"
			lcType = "string"
		Case lcFoxType $ "N" or lcFoxType $ "F"
			lcType = "float"
		Case lcFoxType $ "YB"
			lcType = "number"
		Case lcFoxType = "L"
			lcType = "boolean"
		Case lcFoxType = "O"
			lcType = "object"
		Case lcFoxType = "I"
			lcType = "i4"
		Case lcFoxType = "D"
			lcType = "date"
		Case lcFoxType = "T"
			lcType = "datetime"
		Otherwise
			lcType = lcFoxType
		Endcase

		Return lcType
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Changes XML Types to Fox Types.
	*==============================================================================================
	Procedure xmltypetofoxtype
		Lparameter lcXMLtype
		Local lcType

		*** Data is in Fox format already - just return it
		If THIS.lusefoxtypes
			Return lcXMLtype
		Endif

		*** strip off dt namespace - MS SOAP bullshit
		lcXMLtype = STRTRAN(lcXMLtype,"dt:","")

		Do CASE
		Case lcXMLtype $ "string,char,uri,uuid,bin.hex"
			lcType = "C"
			*!*	   CASE lcXMLType = "bin.hex"
			*!*	      lcType = "M"
		Case lcXMLtype $ "number,r4,r8,float,fixed.14.4,float.IEEE.754.32,float.IEEE.754.64"
			lcType = "N"
		Case lcXMLtype $ "integer,i4,i1,i2,i8,ui2,ui4,ui8"
			lcType = "I"
		Case lcXMLtype = "boolean"
			lcType = "L"
		Case lcXMLtype = "object"
			lcType = "O"
		Case lcXMLtype $ "date,date.tz"
			lcType = "D"
		Case lcXMLtype $ "datetime,datetime.tz"
			lcType = "T"
		Case lcXMLtype = "record" or lcXMLtype="object"
			lcType = "O"
		Otherwise
			lcType = "string"
		Endcase

		Return lcType
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Uses the structure information of to build an object on the fly.
	*==============================================================================================
	Procedure BuildObjectFromXML
		Lparameter loObjectStructure
		Local loObject
		Local loAttributes, lcField, lcType

		loObject = .NULL.

		loObject = CREATE(THIS.cobjectclass)
		For EACH loField IN loObjectStructure.ChildNodes
			loAttributes = loField.ATTRIBUTES
			lcField = loField.NodeName

			loObject.ADDPROPERTY(lcField)
			lcType = THIS.xmltypetofoxtype(loAttributes.GetNamedItem("type").TEXT)
			Do CASE
			Case lcType = "C"
				loObject.&lcField = ""
			Case lcType = "N"
				loObject.&lcField = 0
			Case lcType = "L"
				loObject.&lcField = .F.
			Case lcType $ "D"
				loObject.&lcField = {}
			Case lcType $ "T"
				loObject.&lcField = {  /  /  :  }
			Case lcType = "U"
				loObject.&lcField = .NULL.
				*      CASE lcType = "O"
				*         loObject.&lcField = .NULL.
			Otherwise
				*** Must create an object first then set to .NULL.
				*** to get Fox to read the type right
				loObject.&lcField = CREATE("Relation")
				loObject.&lcField = .NULL.
			Endcase
		Endfor

		Return loObject
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Parses an XML cursor into the cursor using an XML element base node as input.
	*==============================================================================================
	Procedure ParseXMLToCursor
		Lparameter loData
		Local lnFields, laFields(1),lnF, lcType, lcField
		Local lcOldDate, lnOldHours, lcOldCentury, lnOldStrictDate
		Local loValue, lcValue

		lcOldDate = SET("DATE")
		lnOldHours = SET("HOURS")
		lcOldCentury = SET("CENTURY")
		lnOldStrictDate = SET("STRICTDATE")

		Set HOURS TO 24
		Set DATE TO YMD
		Set CENTURY ON
		Set STRICTDATE TO 0

		lnFields = AFIELDS(laFields)

		For EACH loRow IN loData.ChildNodes
			Append BLANK
			_lcXML = loRow.XML
			For lnF = 1 TO lnFields
				lcField = LOWER(laFields[lnF,1])
				lcType  = laFields[lnF,2]

				*** This code uses the parser for individual fields
				loValue = loRow.SelectSingleNode(lcField)
				If ISNULL(loValue)
					Loop
				Endif
				lcValue = loValue.TEXT
				loValue = 0

				Do CASE
				Case lcValue = "NULL"
					lcValue = .NULL.
				Case lcType $ "CM"
					*lcValue =
				Case lcType $ "NIFY"
					lcValue = VAL(lcValue)
				Case lcType = "T"
					lcValue = CTOT(STRTRAN(lcValue,"T"," "))
				Case lcType = "D"
					lcValue = CTOD(STRTRAN(lcValue,"T"," "))
				Case lcType = "L"
					If THIS.lusefoxtypes
						lcValue = EVAL(lcValue)
					Else
						If lcValue = "1" or lcValue = "True"
							lcValue = .T.
						Else
							lcValue = .F.
						Endif
					Endif
				Case lcType = "G"
					*** Ignore
					Loop
				Otherwise
					lcValue = EVAL(lcValue)
				Endcase
				Replace (lcField) WITH lcValue
			Endfor
		Endfor

		Set DATE TO &lcOldDate
		Set HOURS TO lnOldHours
		Set CENTURY &lcOldCentury
		Set STRICTDATE TO lnOldStrictDate

		Return .T.
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Builds a cursor from the XML datastructure tags. Pass in the datastructure XML DOM element object.
	*==============================================================================================
	Procedure BuildCursorFromXML
		Lparameter loDataStructure, lcAlias
		Local lnF, lnSize, laFields(1)
		Local loAttributes, loPrecision

		If !ISNULL(loDataStructure)
			If loDataStructure.ChildNodes.Length = 0
				This.cerrormsg = "No rows available"
				This.lerror = .T.
				Return .F.
			Endif
			lnSize = loDataStructure.ChildNodes(0).ChildNodes.LENGTH
			Dimension laFields[lnSize,4]
			lnF=0
			For EACH loField IN loDataStructure.ChildNodes(0).ChildNodes
				lnF=lnF+1
				loAttributes = loField.ATTRIBUTES
				laFields[lnF,1] = loField.NodeName
				laFields[lnF,2] = THIS.xmltypetofoxtype(loAttributes.GetNamedItem("type").TEXT)
				laFields[lnF,3] = INT(VAL(loAttributes.GetNamedItem("size").TEXT))

				If laFields[lnF,3] = XML_SCHEMA_MEMOSIZE
					laFields[lnF,2] = "M"
					laFields[lnF,3] = 0
				Endif

				loPrecision = loAttributes.GetNamedItem("precision")
				If !ISNULL(loPrecision)
					laFields[lnF,4] = VAL(loPrecision.TEXT)
				Else
					laFields[lnF,4] = 0
				Endif

				*** Must check for memos by checking size
				***	If laFields[lnF,2] = "C" and laFields[lnF,3] = XML_SCHEMA_MEMOSIZE
			    If laFields[lnF,2] = "C" and laFields[lnF,3] > 254 And laFields[lnF,3] <= XML_SCHEMA_MEMOSIZE
					laFields[lnF,2] = "M"
					laFields[lnF,3] = "4"
				Endif
			Endfor

			Create CURSOR (lcAlias) FROM ARRAY laFields
		Else
			Sele (lcAlias)
		Endif
		Return .T.
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates the DTD for a data definition. The definition is created only the data definition not a complete DTD. It's missing the DTD header and end as well as the root doc entity.
	*==============================================================================================
	Procedure CreateDataStructureDTD
		Lparameter lcName, lcRowName, loRS
		Local lcOutput, lnF, lcRow, lnSize, lnPrecision, lcType
		Local lcSpace, lnFields

		If EMPTY(lcName)
			lcName = lower(Alias())
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif

		lcSpace = SPACE(10)

		lcOutput = "<!ELEMENT " + lcName + " (" + lcRowName + ")*>" + CRLF

		If VARTYPE(loRS) = "O"
			Dimension laFields[1]
			lnFields = THIS.ADOFields(loRS,@laFields)
		Else
			lnFields = AFIELDS(laFields)
		Endif

		lcOutput = lcOutput + "<!ELEMENT " + lcRowName + " ("
		For lnF=1 to lnFields
			laFields[lnF,1] = lower(laFields[lnF,1])
			If lnF < lnFields
				lcOutput = lcOutput + laFields[lnF,1] + ","
			Else
				lcOutput = lcOutput + laFields[lnF,1]
			Endif
		Endfor
		lcOutput = lcOutput + ")>" + CRLF

		For lnF=1 to lnFields
			lcType = laFields[lnF,2]

			*** Override length and precision
			Do CASE
			Case lcType = "M"
				lnSize = XML_SCHEMA_MEMOSIZE
				lnPrecision = 0
			Case lcType = "Y"
				lnSize = 20
				lnPrecision = 4
			Otherwise
				lnSize = laFields[lnF,3]
				lnPrecision = laFields[lnF,4]
			Endcase

			lcRow = ;
				"<!ELEMENT " + laFields[lnF,1] + " (#PCDATA)>" + CRLF +;
				"<!ATTLIST " + laFields[lnF,1] + CRLF + ;
				lcSpace + 'type CDATA #FIXED "' + THIS.foxtypetoxmltype(lcType) + '"' + CRLF+;
				lcSpace + 'size CDATA #FIXED "' + TRANSF(lnSize) + '"' + CRLF

			If !EMPTY(lnPrecision)
				lcRow = lcRow +  ;
					lcSpace + 'precision CDATA #FIXED "' + TRANSF(lnPrecision) + '"' + CRLF
			Endif
			lcOutput = lcOutput + lcRow +;
				'>' + CRLF
		Endfor

		Return  lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates the DTD portion of the Object. The definition is created only the data definition not a complete DTD. It's missing the DTD header and end as well as the root doc entity.
	*==============================================================================================
	Procedure CreateObjectStructureDTD
		Lparameter loObject, lcName
		Local lnPropCount, lnF, lcProperty, lcOutput, laFields(1)
		Local lcSpace, lcType

		If EMPTY(lcName)
			If VARTYPE(loObject.CLASS) = "C"
				lcName = loObject.CLASS
			Else
				lcName = "object"
			Endif
		Endif

		lcOutput = ""
		lnPropCount = AMEMBERS(laFields,loObject)

		lcSpace = SPACE(10)

		lcOutput = lcOutput + "<!ELEMENT " + lcName + " ("
		For lnF=1 to lnPropCount
			laFields[lnF] = Lower(laFields[lnF])
			lcProperty = laFields[lnF]
			If "," + lcProperty +  "," $ "'" + THIS.cpropertyexclusionlist
				Loop
			Endif
			lcOutput = lcOutput + lcProperty + ","
		Endfor
		lcOutput = LEFT(lcOutput,LEN(lcOutput)-1) + ")>" + CRLF

		For lnF=1 to lnPropCount
			lcProperty = laFields[lnF]
			If "," + lcProperty +  "," $ "," + THIS.cpropertyexclusionlist
				Loop
			Endif

			lcType = TYPE("loObject." + lcProperty)
			If lcType = "O" and THIS.lrecurseobjects
				lcOutput = THIS.CreateObjectStructureDTD(EVAL("loObject." + lcProperty),lcProperty)
				Loop
			Endif
			lcOutput = lcOutput + ;
				"<!ELEMENT " + lcProperty + " (#PCDATA)>" + CRLF +;
				"<!ATTLIST " + lcProperty + " " + ;
				'type CDATA #FIXED "' + THIS.foxtypetoxmltype(lcType) + '" >' + CRLF
		Endfor

		Return  lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Loads an XML string, assigns it to an instance of MS XML and returns a reference to the XML document object.
	*==============================================================================================
	Procedure LoadXML
		Lparameter lcXML, llAsync, llPreserveWhiteSpace
		Local loXML

		This.lerror = .f.
		This.cerrormsg = ""

		If VARTYPE(lcXML) = "O"
			*** Use existing ref if passed in
			loXML = lcXML
		Else
			lcXML=IIF(EMPTY(lcXML),"",lcXML)

			If VARTYPE(THIS.oxml) # "O"
				*** Create if it doesn't exist already
				loXML =  CREATE("Microsoft.XMLDom")
				loXML.Async = llAsync
			Else
				*** If we have one already - reuse it!
				loXML = THIS.oxml
				loXML.Async = llAsync
			Endif
			loXML.LoadXML(lcXML)
		Endif

		*** Check for parsing error
		If TYPE("loxml.parseerror.reason")="C" AND ;
				!EMPTY(loXML.ParseError.reason)
			This.cerrormsg = loXML.ParseError.reason + CRLF + ;
				"Line: " + TRANSFORM(loXML.ParseError.LINE) + CRLF +;
				loXML.ParseError.SrcText
			This.lerror = .T.
			Return .NULL.
		Endif

		loXML.PreserveWhiteSpace = .T.

		Return loXML
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an error structure block of XML. This block is not a free standing document, but meant to be embedded at any level.
	*==============================================================================================
	Procedure createerrorxml
		Lparameter lcErrorMsg, lnErrorNumber, lnIndent
		Local lcXML

		If VARTYPE(lcErrorMsg) # "C"
			Return ""
		Endif

		If VARTYPE(lnIndent) # "N"
			lnIndent = 1
		Endif

		lcXML = ;
			REPL(CHR(9),lnIndent) + "<error>" + CRLF

		If CHR(13) $ lcErrorMsg OR  ">" $ lcErrorMsg OR "<" $ lcErrorMsg OR "&" $ lcErrorMsg OR CHR(0) $ lcErrorMsg
			lcXML = lcXML + REPLICATE(CHR(9),lnIndent + 1) + "<errormessage><![CDATA[" +;
				TRIM(STRTRAN(lcErrorMsg,CHR(0),"&#00;")) + "]]></errormessage>" + CRLF
		Else
			lcXML = lcXML + ;
				REPL(CHR(9),lnIndent + 1) + "<errormessage>" + lcErrorMsg + "</errormessage>" + CRLF
		Endif

		lcXML = lcXML +  IIF(VARTYPE(lnErrorNumber) = "N",;
			REPL(CHR(9),lnIndent + 1) + "<errornumber>" + TRANS(lnErrorNumber) + "</errornumber>" + CRLF  ;
			,"") + ;
			REPL(CHR(9),lnIndent) + "</error>" + CRLF

		Return lcXML
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Special method that can parse XML into an existing object's properties. This method is provided to avoid the IE parser requirement on the client for object parsing. Note: The object must exist - no auto creation from the DTD is supported
	*==============================================================================================
	Procedure xmltoobjectnoparser
		Lparameter lcXML, loObject
		Local lnProperties, lnF, lcXMLField, lcField, lcType, lcValue
		Local laProperties[1]
		Local lcObjXML

		This.lerror = .F.
		This.cerrormsg = ""

		If EMPTY(lcXML)
			This.cerrormsg = "No XML input passed."
			Return .NULL.
		Endif
		If VARTYPE(loObject) # "O"
			This.cerrormsg = "No input object passed."
			Return .NULL.
		Endif


		*** Walk the object and then pull properties
		*** from the XML to repopulate it
		lnProperties = AMEMBERS(laProperties,loObject)

		lnF=0
		For lnF=1 TO lnProperties
			lcField = lower(laProperties[lnF])
			If AT("," + lcField + ",","," + THIS.cpropertyexclusionlist)>0
				Loop
			Endif

			If THIS.lstriptypeprefix
				lcXMLField = SUBSTR(lcField,2)
			Else
				lcXMLField = lcField
			Endif

			If ATC("<" + lcXMLField + ">",lcXML) = 0
				Loop
			Endif

			lcType = TYPE("loObject."+lcField)
			lcValue = THIS.getobjvar(lcXMLField,lcXML)

			Do CASE
			Case lcType $ "CM"
				loObject.&lcField =  STRTRAN(lcValue,"&#00",CHR(0))
			Case lcType $ "NIFY"
				loObject.&lcField = VAL(lcValue)
			Case lcType = "T"
				loObject.&lcField = CTOT(lcValue)
			Case lcType = "D"
				loObject.&lcField = CTOD(lcValue)
			Case lcType = "L"
				If lcValue = "True"
					loObject.&lcField = .T.
				Else
					loObject.&lcField = .F.
				Endif
			Case lcType = "O" AND THIS.lrecurseobjects
				lcObjXML = Extract(lcXML,"<"+lcXMLField+">","</"+lcXMLField+">")
				This.xmltoobjectnoparser(lcObjXML,loObject.&lcField)
			Otherwise
				*** If we have an object
				loObject.&lcField = .NULL.
				*** OTHERWISE  && Do nothing
			Endcase
		Endfor

		Return loObject
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates inner XML fragment from an array.
	*==============================================================================================
	Procedure createarrayxml
		Lparameter laArray, lcName, lcRow, lnIndent
		Local lcOutput, lnF, Y, lnRows, lnCols, lcField, lcType
		Local lvValue, lcTemp

		External ARRAY laArray
		lcRow=IIF(EMPTY(lcRow),lcName+ "_item",lcRow)
		lnIndent=IIF(EMPTY(lnIndent),1,lnIndent)


		lcOutput = REPLICATE(CHR(9),lnIndent) + [<] + lcName + [>] + CRLF
		lnRows = ALEN(laArray,1)
		lnCols = ALEN(laArray,2)

		For lnF=1 TO lnRows
			lvValue = laArray[lnF]
			lcField=lcRow
			lcType = VARTYPE(lvValue)

			Do CASE
			Case ISNULL(lvValue)
				If THIS.lskipemptyelements
					Loop
				Endif
				lcOutput = lcOutput +  REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcField + ">NULL</"+lcField+">" + CRLF
			Case lcType = "C"
				If THIS.lskipemptyelements AND EMPTY(lvValue)
					Loop
				Endif
				If "&" $ lvValue
					lvValue = STRTRAN(TRIM(lvValue),"&","&amp;")
				Endif
				If  ">" $ lvValue
					lvValue = STRTRAN(lvValue,">","&gt;")
				Endif
				If "<" $ lvValue
					lvValue = STRTRAN(lvValue, "<", "&lt;")
				Endif
				lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcField + ">"  + lvValue + "</"+lcField+">" + CRLF
			Case lcType = "D" OR lcType = "T"
				If THIS.lskipemptyelements AND EMPTY(lvValue)
					Loop
				Endif
				lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcField + ">"  + TRANSFORM(lvValue) + "</"+lcField+">" + CRLF
			Case lcType = "L"
				lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent + 1) + "<" + lcField + ">" +;
					IIF( lvValue, "True","False") + "</" + lcField + ">" + CRLF

			Case lcType = "O"
				If THIS.lrecurseobjects
					*** The following *MUST* be separate line or else VFP gets confused
					*** in the recursion levels and generates invalid fields
					lcTemp = THIS.CreateObjectXML( lvValue,lcField,lnIndent+1)
					lcOutput = lcOutput + lcTemp
				Else
					lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent+1) + "<" +lcField + ">(Object)</"+lcField+">" + CRLF
				Endif
			Case lcType = "U"
				lcOutput = lcOutput +  REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcField + ">NULL</"+lcField+">" + CRLF
			Otherwise
				lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcField + ">"  + TRANSFORM(lvValue) + "</"+lcField+">" + CRLF
			Endcase
		Endfor

		Return lcOutput + ;
			REPLICATE(CHR(9),lnIndent) + "</" + lcName + ">" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Executes an ODBC/OleDB backend operation. Works like CursorToXML but takes additional parameters for SQL and connection strings.
	*==============================================================================================
	Procedure sqlcursortoxml
		Lparameter lcSQL, lcConnectString, lcName, lcRowName, lnIndent, llNoHeader
		Local loSQL, lnF, lnSQLHandle
		Local lnResult, lnCount

		lnIndent=IIF(EMPTY(lnIndent),0,lnIndent)

		If EMPTY(lcSQL)
			This.cerrormsg = "No SQL statement provided"
			This.lerror = .T.
			Return .F.
		Endif

		If EMPTY(lcConnectString)
			lcConnectString = THIS.csqlconnectstring
			If EMPTY(lcConnectString)
				This.cerrormsg = "Unable to connect to datasource"
				This.lerror = .T.
				Return .F.
			Endif
		Endif

		lnSQLHandle = SQLStringConnect(lcConnectString)
		If lnSQLHandle < 1
			This.cerrormsg = "Unable to connect to datasource"
			This.lerror = .T.
			Return .F.
		Endif

		If EMPTY(lcName)
			lcName = "TXMLSQLQuery"
		Endif

		lnResult = SQLExec(lnSQLHandle,lcSQL)
		If lnResult = -1
			lnCount = AERROR(laError)
			This.cerrormsg = Extract(laError[2],"Server]",".",,.T.) + "."
			This.lerror = .T.
			SQLDisconnect(lnSQLHandle)
			Return .F.
		Endif

		SQLDisconnect(lnSQLHandle)

		If lnResult = 1
			*** Only one cursor was returned so let's just render it
			Return THIS.CursorToXML(lcName, lcRowName, lnIndent, llNoHeader)
		Endif

		Return THIS.MultiCursorToXML(lcName,lnResult)
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Handles creating a single XML document of multiple cursors named in SQL Passthrough Execute mult-result fasion.
	*==============================================================================================
	Procedure MultiCursorToXML
		Lparameter lcCursorName, lnCount, lcRowName, lnIndent
		Local lnF, lcXML

		If EMPTY(lcCursorName)
			lcCursorName = lower(ALias())
		Endif
		If EMPTY(lnCount)
			lnCount = 0
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lnIndent)
			lnIndent = 0
		Endif

		lcXML = REPLICATE(CHR(9), lnIndent) + "<" + THIS.cdocrootname + ">" + CRLF

		*** Encode each cursor and concat
		For lnF=1 to lnCount
			If lnF=1
				Sele (lcCursorName)
				lcXML = lcXML + THIS.CreateCursorXML(lcCursorName, lcRowName, lnIndent+1)
			Else
				Sele (lcCursorName + TRANS(lnF-1))
				lcXML = lcXML + THIS.CreateCursorXML(lcCursorName + TRANS(lnF-1), lcRowName, lnIndent)
			Endif
		Endfor

		Return THIS.cxmlheader + lcXML + ;
			REPLICATE(CHR(9), lnIndent) + "</" + THIS.cdocrootname + ">" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Takes an ADO Recordset and converts it to XML.
	*==============================================================================================
	Procedure adotoxml
		Lparameter loRS, lcName, lcRowName, lnIndent, llNoHeader
		Local lcOutput, lnFields,lnF

		This.lerror = .F.
		This.cerrormsg = ""

		If VARTYPE(loRS) # "O"
			This.lerror = .T.
			This.cerrormsg = "No Recordset Object passed to ADOToXML()."
			Return ""
		Endif
		If !llNoHeader
			lcOutput = THIS.cxmlheader
		Else
			lcOutput = ""
		Endif

		If EMPTY(lcName)
			lcName = LOWER(ALIAS())
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lnIndent)
			lnIndent = 0
		Endif

		If THIS.lcreatedatastructure
			lcOutput = lcOutput + ;
				"<!DOCTYPE " + THIS.cdocrootname + " [" + CRLF + ;
				"<!ELEMENT " + THIS.cdocrootname + " (" + lcName + ")>" + CRLF + ;
				THIS.CreateDataStructureDTD(lcName, lcRowName, loRS) + CRLF + ;
				"]>" + CRLF + CRLF

		Endif

		lcOutput = lcOutput + REPLICATE(CHR(9), lnIndent) + "<" + THIS.cdocrootname + ">" + CRLF


		Return lcOutput + THIS.CreateADOXML(loRS, lcName, lcRowName, lnIndent) +;
			REPLICATE(CHR(9) , lnIndent) + "</" + THIS.cdocrootname + ">" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates XML from an ADO RecordSet. Low Level function that creates only an XML fragment without a header.
	*==============================================================================================
	Procedure CreateADOXML
		Lparameter loRS, lcName, lcRowName, lnIndent
		Local lcOutput, lnFields, lnF, lvValue, lcValue, lcFieldName, lcFieldType
		Local lcOldCentury, lcTime, lnOldHours, lcOldDate, lcOldMark
		Local loSB

		#INCLUDE ADO.H

		If EMPTY(lcName)
			lcName = "table"
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lnIndent)
			lnIndent = 1
		Endif

		lcOldDate = SET("DATE")
		lnOldHours = SET("HOURS")
		lcOldCentury = SET("CENTURY")
		lcOldMark = SET("MARK")

		Set HOURS TO 24
		Set DATE TO YMD
		Set CENTURY ON
		Set MARK TO "-"

		Dimension laFieldList[1]
		lnFields = THIS.ADOFields(loRS,@laFieldList)

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append(REPLICATE(CHR(9),lnIndent))
			.Append([<])
			.Append(lcName)
			.Append([>])
			.Append(CRLF)

			*** Now loop through table
			Do WHILE !loRS.Eof
				*** Build a Field String
				lcValue=""

				.Append(REPLICATE(CHR(9),lnIndent + 1))
				.Append("<")
				.Append(lcRowName)
				.Append(">")
				.Append(CRLF)

				For lnF=1 TO lnFields
					lcFieldName=LOWER(laFieldList[lnF,1])
					lcFieldType=laFieldList[lnF,2]

					lvValue=loRS.Fields(lnF-1).value

					Do CASE
					Case ISNULL(lvValue)
						lcValue="NULL"
					Case lcFieldType = "C" or lcFieldType = "M"
						If EMPTY(lvValue)
							.Append(REPLICATE(CHR(9),lnIndent + 2))
							.Append("<")
							.Append(lcFieldName)
							.Append("/>")
							.Append(CRLF)
							Loop
						Else
							If CHR(13) $ lvValue OR  ">" $ lvValue OR "<" $ lvValue OR "&" $ lvValue or CHR(0) $ lvValue
								.Append(REPLICATE(CHR(9),lnIndent + 2))
								.Append("<")
								.Append(lcFieldName)
								.Append("><![CDATA[")
								.Append(TRIM(STRTRAN(lvValue,CHR(0),"&#00;")))
								.Append("]]></")
								.Append(lcFieldName)
								.Append(">")
								.Append(CRLF)

								Loop
							Else
								lcValue = TRIM(lvValue)
							Endif
						Endif
					Case lcFieldType="L"
						If THIS.lusefoxtypes
							lcValue=IIF(lvValue,".T.",".F.")
						Else
							lcValue=IIF(lvValue,"1","0")
						Endif
					Case lcFieldType = "D"
						If EMPTY(lvValue)
							lcValue = ""
						Else
							lcValue = DTOC(lvValue)
						Endif
					Case lcFieldType = "T"
						*lcTime = TTOC(lvValue)
						If !EMPTY(lvValue)
							lcValue = STRTRAN(TTOC(lvValue)," ","T")
							*lcValue = DTOS(lvValue) + "T" + SUBSTR(lcTime,AT(" ",lcTime)+1)
						Else
							lcValue = ""
						Endif

					Case lcFieldType = "G"
						Loop  &&& General fields are not supported
					Otherwise
						lcValue = TRANSFORM(lvValue)
					Endcase

					.Append(REPLICATE(CHR(9),lnIndent + 2))
					.Append("<")
					.Append(lcFieldName)
					.Append(">")
					.Append(lcValue)
					.Append("</")
					.Append(lcFieldName)
					.Append(">")
					.Append(CRLF)
				Endfor && lnF=1 TO lnFields

				.Append(REPLICATE(CHR(9),lnIndent + 1))
				.Append("</")
				.Append(lcRowName)
				.Append(">")
				.Append(CRLF)

				loRS.MoveNext()
			Enddo

			Set DATE TO &lcOldDate
			Set HOURS TO lnOldHours
			Set CENTURY &lcOldCentury
			Set MARK TO (lcOldMark)

			.Append(REPLICATE(CHR(9),lnIndent))
			.Append("</")
			.Append(lcName)
			.Append(">")
			.Append(CRLF)
			
			lcOutput = .GetString()
		EndWith
		loSB = Null
		
		Return lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an array of fields in VFP compatible format.
	*==============================================================================================
	Protected PROCEDURE ADOFields
		Lparameter loRS, laFieldList
		Local lnF
		Local lnFields, lnFieldType

		lnFields = loRS.Fields.Count
		Dimension laFieldList[lnFields,4]

		For lnF=0 to lnFields-1
			laFieldList(lnF+1,1)= loRS.Fields(lnF).Name
			laFieldList(lnF+1,3) = loRS.Fields(lnF).DefinedSize
			laFieldList(lnF+1,4) = loRS.Fields(lnF).NumericScale
			lnfieldtype=loRS.Fields(lnF).Type

			Do CASE
			Case INLIST(lnfieldtype,ADCHAR,ADBSTR)
				laFieldList(lnF+1,2) = "C"
			Case INLIST(lnfieldtype,ADVARCHAR,ADLONGVARCHAR,;
					ADWCHAR,ADVARWCHAR,ADLONGVARWCHAR,;
					ADBINARY,ADVARBINARY,ADLONGVARBINARY)
				laFieldList(lnF+1,2) = "M"
			Case lnfieldtype = adBoolean
				laFieldList(lnF+1,2) = "L"
			Case INLIST(lnfieldtype,adDate, adDBDate)
				laFieldList(lnF+1,2) = "D"
			Case INLIST(lnfieldtype,adDBTime, adDBTimeStamp)
				laFieldList(lnF+1,2) = "T"
			Case lnfieldtype = ADNUMERIC
				laFieldList(lnF+1,2) = "N"
				laFieldList(lnF+1,3) = loRS.Fields(lnF).Precision
			Case INLIST(lnfieldtype,adInteger,adSmallInt,adTinyInt,adUnsignedInt,;
					adUnsignedTinyInt,adUnsignedSmallInt,adUnsignedBigInt)
				laFieldList(lnF+1,2) = "I"
			Case INLIST(lnfieldtype,adCurrency)
				laFieldList(lnF+1,2) = "Y"
			Case lnfieldtype =  adDouble
				laFieldList(lnF+1,2) = "B"
				laFieldList(lnF+1,3) = loRS.Fields(lnF).Precision
			Case lnfieldtype = adSingle
				laFieldList(lnF+1,2) = "F"
				laFieldList(lnF+1,3) = loRS.Fields(lnF).Precision
			Otherwise
				Wait window "Unknown field type: " + TRANS(lnfieldtype)
			Endcase

			*   ? lnF,lnFieldType,laFieldList(lnF+1,1),laFieldList(lnF+1,2),laFieldList(lnF+1,3),laFieldList(lnF+1,4)
		Endfor

		Return lnFields
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Parses XML into an array. Low Level function only.
	*==============================================================================================
	Procedure parsexmltoarray
		Lparameter loXMLObject, laArray
		Local lnSize, lnF, loObject, lcField, lcType, lnProperties, loProperty
		Local laProperties[1], loProperty, lcValue
		Local lcName, loRows, lnRows

		If ISNULL(loXMLObject)
			This.cerrormsg = "No data provided for element"
			Return .NULL.
		Endif

		*** Walk the object and then pull properties
		*** from the XML to repopulate it
		lcName = loXMLObject.NodeName
		loRows = loXMLObject.SelectNodes(loXMLObject.NodeName + "_item")
		lnRows = loRows.length

		lcValue = laArray[1]
		lcType = VARTYPE(laArray[1])

		If lcType = "O"
			Dimension laArray[lnRows]
			For lnF = 1 to lnRows
				laArray[lnF] = CopyObject(lcValue)   && New Obj ref created
			Endfor
			lcValue = 0
		Else
			Dimension laArray[lnRows]
		Endif

		lnF=0
		For EACH oRow in loRows
			lnF= lnF + 1

			*** If array item one is an object assume Object Array
			*** NO TYPE CHECKS OCCUR
			If lcType = "O"
				*** First element MUST CONTAIN object
				This.ParseXMLToObject(oRow,laArray[lnF])

				Loop
			Endif

			lcValue = oRow.TEXT

			Do CASE
			Case lcType $ "CM"
				laArray[lnF] =  STRTRAN(lcValue,"&#00;",CHR(0))
			Case lcType $ "NIFY"
				laArray[lnF] = VAL(lcValue)
			Case lcType = "T"
				laArray[lnF] = CTOT(lcValue)
			Case lcType = "D"
				laArray[lnF] = CTOD(lcValue)
			Case lcType = "L"
				If lcValue = "True"
					laArray[lnF] = .T.
				Else
					laArray[lnF] = .F.
				Endif
			Otherwise
				*** If we have an object
				laArray[lnF] = .NULL.
				*** OTHERWISE  && Do nothing
			Endcase
		Endfor

		Return
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an Element node line with XML tag delimiters and line break.
	*==============================================================================================
	Procedure addelement
		Lparameter lcDispField, lvValue, lnIndent, lcAttributes
		Local lcOldDate, lnOldHours, lcOldCentury,lcOldMark, lcType, lcOutput
		Local lcResult

		lnIndent=IIF(VARTYPE(lnIndent) # "N",2,lnIndent)
		If EMPTY(lcAttributes)
			lcAttributes = ""
		Else
			lcAttributes = " " + lcAttributes
		Endif

		lcType = VARTYPE(lvValue)
		lcOutput = ""

		Do CASE
		Case ISNULL(lvValue)
			If THIS.lskipemptyelements
				Loop
			Endif
			lcOutput = lcOutput +  REPLICATE(CHR(9),lnIndent) + "<" +lcDispField +  lcAttributes + ">NULL</"+lcDispField+">" + CRLF
		Case lcType = "C"
			If THIS.lskipemptyelements AND EMPTY(lvValue)
				Loop
			Endif

			If EMPTY(lvValue)
				Return  REPLICATE(CHR(9),lnIndent ) + "<" + lcDispField + lcAttributes + "/>" + CRLF
			Else
				If "&" $ lvValue
					lvValue = STRTRAN(TRIM(lvValue),"&","&amp;")
				Endif
				If  ">" $ lvValue
					lvValue = STRTRAN(lvValue,">","&gt;")
				Endif
				If "<" $ lvValue
					lvValue = STRTRAN(lvValue, "<", "&lt;")
				Endif
				Return REPLICATE(CHR(9),lnIndent ) + "<" + lcDispField + lcAttributes +  ">" + ;
					TRIM(lvValue) + ;
					"</" + lcDispField + ">" + CRLF
			Endif
		Case lcType = "D" OR lcType = "T"
			If THIS.lskipemptyelements AND EMPTY(lvValue)
				Loop
			Endif

			lcOldDate = SET("DATE")
			lnOldHours = SET("HOURS")
			lcOldCentury = SET("CENTURY")
			lcOldMark = SET("MARK")

			Set HOURS TO 24
			Set DATE TO YMD
			Set CENTURY ON
			Set MARK TO "-"

			lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent) + ;
				"<" +lcDispField + lcAttributes +  ">"  + ;
				IIF(!EMPTY(lvValue),STRTRAN( TRANSFORM(lvValue)," ","T" ),"") + ;
				"</"+lcDispField+">" + CRLF

			Set DATE TO &lcOldDate
			Set HOURS TO lnOldHours
			Set CENTURY &lcOldCentury
			Set MARK TO (lcOldMark)

		Case lcType = "L"
			lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent) + "<" + lcDispField + lcAttributes +  ">" +;
				IIF( lvValue, "1","0") + "</" + lcDispField + ">" + CRLF
		Case lcType = "O"
			lcResult = THIS.CreateObjectXML(lvValue,lcDispField, lnIndent)
			If !EMPTY(lcAttributes)
				lcResult = STRTRAN(lcResult,"<" + lcDispField + ">","<" + lcDispField + " " + lcAttributes + ">")
			Endif
			Return lcResult
		Otherwise
			lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent) + "<" +lcDispField + lcAttributes + ">"  + TRANSFORM(lvValue) + "</"+lcDispField+">" + CRLF
		Endcase

		Return lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Simplistic method that sets an element value. This method works only on simple XML structures that have a single tag of each kind only. Won't work on hierarchical structures where tag names can be duplicated.
	*==============================================================================================
	Procedure setelement
		Lparameter lcElement, lcValue, lcXMLDoc
		Local lnLoc, lnLoc2

		If EMPTY(lcXMLDoc)
			lcXMLDoc = THIS.cbody
		Endif

		lnLoc = AT("<" + lcElement + ">",lcXMLDoc)
		lnLoc2 = AT("</" + lcElement +  ">",lcXMLDoc)

		If lnLoc = 0
			*** Possibly add a new tag?
			Return .F.
		Endif
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Encodes an XML string into full UTF-8 format.
	*==============================================================================================
	Procedure encodexml
		Lparameters lcXML
		Local oxml,lcFile, lcUTF, lnSize, lnResult
		Local lnLength

		#Define USE_API .T.

		#If USE_API
			*!*	   DECLARE INTEGER StringToUTF8 ;
			*!*	      IN wwIPStuff.DLL ;
			*!*	      STRING lcText,;
			*!*	      STRING @lcUTF

			Declare INTEGER WideCharToMultiByte IN WIN32API ;
				INTEGER,;
				INTEGER,;
				STRING,;
				INTEGER,;
				STRING @,;
				INTEGER,;
				INTEGER,;
				STRING

			lnSize = LEN(lcXML)
			lcUTF = SPACE(lnSize *2 + 2)
			#Define CP_UTF8    65001
			lnResult = WideCharToMultiByte( CP_UTF8,0,STRCONV(lcXML,5),lnSize,@lcUTF,lnSize * 2 + 2,0,NULL)
			If lnResult = 0
				Return ""
			Else
				Return LEFT(lcUTF,lnResult)
			Endif

		#Else
			Declare INTEGER UTF8Encode ;
				IN wwIPStuff.DLL ;
				STRING lcText,;
				STRING @lcUTF
		#Endif

		lcUTF = SPACE(LEN(lcXML) * 2 + 2)

		#If !USE_API
			lnLength = UTF8Encode(lcXML,@lcUTF)
		#Endif
		If lnLength = 0
			Return ""
		Endif

		Return LEFT(lcUTF,lnLength)

		#UNDEFINE USE_API
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- This method provides conversion from a VFP Cursor to an ADO recordset. It's provided as part of this class because it uses XML output and requires proper encoding.
	*==============================================================================================
	Procedure cursortors
		Local lcXML, lcFile
		lcXML = THIS.CursorToADOXML()

		lcFile = SYS(2023) + "\" + SYS(2015) + ".xml"
		File2Var(lcFile,loXML.encodexml(lcXML))

		oRS = CREATEOBJECT("AdoDB.RecordSet")
		With oRS
			.CursorType = 0 		&& adOpenForwardOnly
			.LockType = 4 			&& adLockBatchOptimistic
			.CursorLocation = 3 	&& adUseClient
			.CacheSize = 200
			.Open(lcFile)  && Load as XML document
		EndWith

		Erase (lcFile)

		Return oRS
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Loads an XML string from an HTTP based URL with an optional post buffer and optional username and password info.
	*==============================================================================================
	Procedure loadurl
		Lparameter lcUrl, lcPostBuffer, lcUserName, lcPassword
		Local lnSize, lcData, lnResult, llHTTPS, loIP
		Local lcResult

		This.cerrormsg = ""
		This.lerror = .F.

		*loIP = CREATE("wwIPStuff")
		loIP = CREATE("wwHTTP")

		If !EMPTY(lcPostBuffer)
			*** Raw buffer post - XML Data only
			loIP.AddPostKey("",lcPostBuffer)
		Endif

		*** Now call new HTTPGet to pull the actual data
		lcResult = loIP.HTTPGet(lcUrl,lcUserName,lcPassword)
		If !EMPTY(lcResult)
			Return lcResult
		Else
			If loIP.nError # 0
				This.lerror = .T.
				This.cerrormsg = loIP.cerrormsg
			Endif
		Endif

		Return ""
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Checks to see if this version of the parser is bugged.
	*==============================================================================================
	Procedure ismsxmlbug
		Lparameter llNoUI,llForceFail
		Private oxml
		Local loEval

		oxml=CREATE("Microsoft.XMLDOM")

		loEval = CREATE("wwEval")
		loEval.Evaluate([ oXML.LoadXML("<?XML?>") ])

		If loEval.lerror or llForceFail
			If !llNoUI AND ;
					MessageBox("The version of MSXML.DLL on your system contains" + CHR(13) +;
					"a bug that causes undocumented COM errors. It is" + CHR(13) + ;
					"recommended that you update MSXML to a newer version." + CHR(13) + CHR(13) +;
					"Would you like more information from the Web?",32+4,"msXML Bug") = 6
				GoUrl("http://www.west-wind.com/webconnection/msxml.asp")
			Endif
			Return .T.
		Endif

		Return .F.
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates a schema for the data structure of the document.
	*==============================================================================================
	Procedure createdatastructureschema
		Lparameter lcName, lcRowName, loRS, lcSchemaID
		Local lcOutput, lnF, lcRow, lcType, lnFields, lcSpace, loRS, lcAttributes, lcRowName, lnSize, lnPrecision

		If EMPTY(lcName)
			lcName = lower(Alias())
		Endif
		If EMPTY(lcRowName)
			lcRowName = "row"
		Endif
		If EMPTY(lcSchemaID)
			lcSchemaID = "Schema"
		Endif

		lcSpace = SPACE(10)

		lcOutput = ;
			[<Schema name="]+ lcSchemaId +[" xmlns="urn:schemas-microsoft-com:xml-data" xmlns:dt="urn:schemas-microsoft-com:datatypes">] + CRLF +;
			[   <ElementType name="] + lcName + + [" content="eltOnly" model="closed" order="many">] + CRLF +;
			[		<element type="] + lcRowName + [" />] + CRLF +;
			[	</ElementType>] +CRLF + ;
			[	<ElementType name="] + lcRowName + [" content="eltOnly" model="closed" order="many">] + CRLF

		If VARTYPE(loRS) = "O"
			Dimension laFields[1]
			lnFields = THIS.ADOFields(loRS,@laFields)
		Else
			lnFields = AFIELDS(laFields)
		Endif

		For lnF=1 to lnFields
			laFields[lnF,1] = LOWER(laFields[lnF,1])
			lcOutput = lcOutput + [		<element type="] +laFields[lnF,1] + ["/>]  + CRLF
		Endfor

		lcOutput = lcOutput + [	</ElementType>] + CRLF
		lcAttributes = ""

		For lnF=1 to lnFields
			lcType = laFields[lnF,2]
			*** Override length and precision
			Do CASE
			Case lcType = "M"
				lnSize = XML_SCHEMA_MEMOSIZE
				lnPrecision = 0
			Case lcType = "Y"
				lnSize = 20
				lnPrecision = 4
			Otherwise
				lnSize = laFields[lnF,3]
				lnPrecision = laFields[lnF,4]
			Endcase

			lcType = THIS.foxtypetoxmltype(lcType)

			lcOutput = lcOutput + ;
				[	<ElementType name="] + laFields[lnF,1] + [" content="textOnly" model="closed" dt:type="]+ lcType + [">] + CRLF +;
				[		<AttributeType name="type"/>] + CRLF +;
				[		<attribute type="type" default="]+ lcType +["/>] + CRLF +;
				[		<AttributeType name="size"/>] + CRLF + ;
				[		<attribute type="size" default="]+TRANSFORM(lnSize)+["/>] + CRLF +;
				IIF(lnPrecision # 0,;
				[		<AttributeType name="precision"/>] + CRLF + ;
				[		<attribute type="precision" default="]+TRANSFORM(lnPrecision)+["/>] + CRLF,;
				[]) +;
				[	</ElementType>] + CRLF
		Endfor


		Return lcOutput + "</Schema>" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates a XData schema for the object passed in.
	*==============================================================================================
	Procedure createobjectstructureschema
		Lparameter loObject, lcName,  lcSchemaID, lnRecurseType
		Local lnPropCount, lnF, lcProperty, lcType, lcOutput, laFields(1), lcObjectHeaders, lcObjectProperties, lcDispField

		If EMPTY(lcName)
			If VARTYPE(loObject.CLASS) = "C"
				lcName = loObject.CLASS
			Else
				lcName = "object"
			Endif
		Endif


		If EMPTY(lnRecurseType)
			lnRecurseType = 0
		Endif
		If EMPTY(lcSchemaID)
			lcSchemaID = "Schema"
		Endif

		If lnRecurseType = 0
			lcOutput = ;
				[<Schema name="] + lcSchemaID + [" xmlns="urn:schemas-microsoft-com:xml-data" xmlns:dt="urn:schemas-microsoft-com:datatypes">] + CRLF +;
				[	<ElementType name="] + lcName + [" content="eltOnly" model="closed" order="many">] + CRLF
		Else
			lcOutput = ""
		Endif

		lnPropCount = AMEMBERS(laFields,loObject)

		lcObjectHeaders = ""      && Top level objects
		lcObjectProperties = ""   && Properties/Attribute descripts

		If lnRecurseType = 0 OR lnRecurseType = 1
			For lnF=1 TO lnPropCount
				lcProperty = LOWER(laFields[lnF])
				If "," + lcProperty + "," $ "," + THIS.cpropertyexclusionlist + ","
					Loop
				Endif

				If THIS.lstriptypeprefix
					lcDispField = SUBSTR(lcProperty,2)
				Else
					lcDispField = lcProperty
				Endif

				If THIS.lrecurseobjects
					If TYPE("loObject." + lcProperty) = "O"
						lcObjectHeaders = lcObjectHeaders + ;
							[	<ElementType name="] + lcDispField +  [" content="eltOnly" model="closed" order="many">] + CRLF +;
							THIS.createobjectstructureschema(EVALUATE("loObject." + lcProperty),lcDispField,,1)
						lcOutput = lcOutput + [		<element type="] + lcDispField + ["/>] + CRLF
						Loop
					Endif
				Endif

				lcOutput = lcOutput + [		<element type="] + lcDispField + ["/>]  + CRLF
			Endfor

			lcOutput = lcOutput + [	</ElementType>] + CRLF  + lcObjectHeaders
		Endif

		If lnRecurseType = 1
			Return lcOutput + lcObjectHeaders
		Endif

		For lnF=1 TO lnPropCount
			lcProperty = LOWER(laFields[lnF])
			If "," + lcProperty + "," $ "," + THIS.cpropertyexclusionlist + ","
				Loop
			Endif
			lcType = THIS.foxtypetoxmltype(TYPE("loObject." + lcProperty))

			If THIS.lstriptypeprefix
				lcDispField = SUBSTR(lcProperty,2)
			Else
				lcDispField = lcProperty
			Endif

			If THIS.lrecurseobjects AND lcType = "object"
				lcObjectProperties = lcObjectProperties + THIS.createobjectstructureschema(EVALUATE("loObject." + lcProperty),lcDispField,,2)
				Loop
			Endif

			lcObjectProperties = lcObjectProperties + ;
				[	<ElementType name="] + LOWER(lcDispField) + [" content="textOnly" model="closed" dt:type="]+ lcType + [">] + CRLF +;
				[		<AttributeType name="type"/>] + CRLF +;
				[		<attribute type="type" default="]+ lcType +["/>] + CRLF +;
				[	</ElementType>] + CRLF
		Endfor

		lcOutput = lcOutput + lcObjectProperties

		If lnRecurseType = 2
			Return lcObjectProperties
		Endif

		Return lcOutput + "</Schema>" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure Init
		This.cpropertyexclusionlist = ;
			",classlibrary,baseclass,comment,controls,objects,controlcount,"+;
			"class,name,parent,parentalias,parentclass,helpcontextid,whatsthishelpid," +;
			"width,height,top,left,tag,picture,onetomany,childalias,childorder,relationalexpr,"
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure adoxmltypetofoxtype
		Lparameter lcXMLtype, lcDBType
		Local lcType

		*** strip off dt namespace - MS SOAP bullshit
		lcXMLtype = STRTRAN(lcXMLtype,"dt:","")

		Do CASE
		Case lcXMLtype $ "string,char,uri,uuid,bin.hex"
			lcType = "C"
		Case lcDBType = "currency"
			lcType = "Y"
			*!*	   CASE lcXMLType = "bin.hex"
			*!*	      lcType = "M"
		Case lcXMLtype = "float"
			lcType = "B"
		Case lcXMLtype = "float.IEEE.754.32"
			lcType = "N"
		Case lcXMLtype = "float.IEEE.754.64"
			lcType = "N"
		Case lcXMLtype $ "number,r4,r8,fixed.14.4"
			lcType = "N"
		Case lcXMLtype $ "int,integer,i4,i1,i2,i8,ui1,ui2,ui4,ui8"
			lcType = "I"
		Case lcXMLtype = "boolean"
			lcType = "L"
		Case lcXMLtype = "object"
			lcType = "O"
		Case lcXMLtype $ "date,date.tz"
			lcType = "D"
		Case lcXMLtype $ "dateTime,datetime,datetime.tz"
			lcType = "T"
		Case lcXMLtype = "record" or lcXMLtype="object"
			lcType = "O"
		Otherwise
			lcType = "C"
		Endcase

		Return lcType
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an updategram for the changes in the current cursor.
	*==============================================================================================
	Procedure xmlupdategram
		Lparameters lcAlias, lcBackEndTable, lcKeyField
		* -lcAlias- the alias of a dirty cursor for which to create an Updategram
		* - lcBackEndTable- the name of the table in the backend database that should be updated
		*  by the updategram. If this parameter is omitted, the alias of the cursor is used
		* -lcKeyField- the name of the field that should be used in the 'Before' node.
		* 				if this parameter is omitted, all fields are used in the 'Before' node.

		Local lcUpdateGram, lnModifiedRecord
		Local lnSelect, lnBufferMode, lnDeleteStatus, lcSync, lcAfterNode, lcBeforeNode
		Local loSB

		lnSelect = SELECT()
		If !EMPTY(lcAlias)
			Select lcAlias
		Else
			lcAlias = ALIAS()
		Endif
		If EMPTY(lcBackEndTable)
			lcBackEndTable = lcAlias
		Endif

		If EMPTY(lcKeyField)
			lcKeyField = ""
		Endif

		lnBufferMode = CURSORGETPROP("Buffering")
		If lnBufferMode <>  5
			Return ""
		Endif
		* Test for changes before looping through fields and records
		If GETNEXTMODIFIED(0, lcAlias) = 0
			Return ""
		Endif

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append([<?xml version="1.0"?>])
			.Append(CR)
			.Append([<ROOT xmlns:updg="urn:schemas-microsoft-com:xml-updategram">])
			.Append(CR)

			* Get the first modified record.
			lnModifiedRecord = GETNEXTMODIFIED(0, lcAlias)
			Do WHILE lnModifiedRecord <> 0
				Go lnModifiedRecord IN (lcAlias)
				lnDeleteStatus = GETFLDSTATE(0)
				If lnDeleteStatus = 4 && New record, but was deleted, do nothing.
					Loop
				Endif
				lcSync = 			[	<updg:sync>] + CR
				Do CASE
				Case lnDeleteStatus = 1 && Existing record, no change in delete status
					lcSync = lcSync + THIS.GetBeforeNode(lcBackEndTable, lcKeyField) + CR + ;
						THIS.GetAfterNode(lcBackEndTable)
				Case lnDeleteStatus = 2 AND DELETED() && Existing record, was deleted
					lcAfterNode = 				[		<updg:after>] + CR
					lcAfterNode = lcAfterNode + [		</updg:after>] + CR
					lcSync = lcSync + THIS.GetBeforeNode(lcBackEndTable, lcKeyField) + CR + lcAfterNode + CR
				Case lnDeleteStatus = 3 && New Record
					lcBeforeNode = 				[		<updg:before>] + CR
					lcBeforeNode = lcBeforeNode + 	[  		</updg:before>] + CR
					lcSync = lcSync + lcBeforeNode + CR + THIS.GetAfterNode(lcBackEndTable)
				Endcase
				lcSync = lcSync + 	[	</updg:sync>] + CR

				.Append(lcSync)
				.Append(CR)

				lnModifiedRecord = GETNEXTMODIFIED(lnModifiedRecord, lcAlias)
			Enddo

			.Append([</ROOT>])
			
			lcUpdateGram = .GetString()
		EndWith
		loSB = Null

		Select (lnSelect)
		Return lcUpdateGram
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Constructs a "updg:before" node from the current record in the current alias.
	*==============================================================================================
	Procedure GetBeforeNode
		Lparameters lcBackEndTable, lcKeyField
		Local lnFieldCount, lcBeforeNode, lcFieldName

		lcBeforeNode = 					[		<updg:before>] + CR
		lcBeforeNode = lcBeforeNode + 	[			<] + lcBackEndTable + [>] + CR

		* If the caller passed in a keyfield name, only use that in the before node.
		* Otherwise, we have to build a list of all fields and their values in the table
		If !EMPTY(lcKeyField)
			lcBeforeNode = lcBeforeNode + [				<] + lcKeyField + [>]
			lcBeforeNode = lcBeforeNode + THIS.VFPValueToXMLValue(EVALUATE(lcKeyField))
			lcBeforeNode = lcBeforeNode + [</] + lcKeyField + [>] + CR
		Else
			lnFieldCount = AFIELDS(laFields)
			For j = 1 TO lnFieldCount
				If laFields[j, 2] <> "M"
					lcFieldName = Lower(laFields[j,1])
					lcBeforeNode = lcBeforeNode + 	[				<] + lcFieldName + [>]
					lcBeforeNode = lcBeforeNode + 	THIS.VFPValueToXMLValue(OLDVAL(lcFieldName))
					lcBeforeNode = lcBeforeNode + 	[</] + lcFieldName + [>] + CR
				Endif
			Endfor
		Endif
		lcBeforeNode = lcBeforeNode + 	[			</] + lcBackEndTable + [>] + CR
		lcBeforeNode = lcBeforeNode + 	[  		</updg:before>] + CR
		Return lcBeforeNode
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Constructs an "updg:after" node from the current record in the current alias.
	*==============================================================================================
	Procedure GetAfterNode
		Lparameters lcBackEndTable
		Local lnFieldCount
		Local lcAfterNode, lcFieldName
		
		lcAfterNode = 				[		<updg:after>] + CR
		lcAfterNode = lcAfterNode +	[			<] + lcBackEndTable + [>] + CR
		lnFieldCount = AFIELDS(laFields)
		For j = 1 TO lnFieldCount
			If INLIST(GETFLDSTATE(j), 2, 4)
				lcFieldName = Lower(laFields[j,1])
				lcAfterNode = lcAfterNode + 	[				<] + lcFieldName + [>]
				lcAfterNode = lcAfterNode + 	THIS.VFPValueToXMLValue(EVAL(lcFieldName))
				lcAfterNode = lcAfterNode + 	[</] + lcFieldName + [>] + CR
			Endif
		Endfor
		lcAfterNode = lcAfterNode +	[			</] + lcBackEndTable + [>] + CR
		lcAfterNode = lcAfterNode + [		</updg:after>] + CR
		Return lcAfterNode
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Converts any of VFP' datatypes to a string suitable for an XML Updategram
	*==============================================================================================
	Procedure VFPValueToXMLValue
		Lparameters lvValue

		Local lcString
		

		Do CASE
		Case VARTYPE(lvValue) = "N"
			lcString = TRANSFORM(lvValue)

		Case VARTYPE(lvValue) = "L"
			lcString = IIF(lvValue, "1", "0")
		Case INLIST(VARTYPE(lvValue), "T", "D")
			If VARTYPE(lvValue) = "D"
				lvValue = DTOT(lvValue)
			Endif
			lcString = PADL(ALLTRIM(STR(YEAR(lvValue))),4,"0") + "-" + ;
				PADL(ALLTRIM(STR(MONTH(lvValue))), 2, "0") + "-" + ;
				PADL(ALLTRIM(STR(DAY(lvValue))), 2, "0") + "T" + ;
				PADL(ALLTRIM(STR(HOUR(lvValue))), 2, "0") + ":" + ;
				PADL(ALLTRIM(STR(MINUTE(lvValue))), 2, "0") + ":" + ;
				PADL(ALLTRIM(STR(SEC(lvValue))), 2, "0")

		Case INLIST(VARTYPE(lvValue), "M", "C")
			lcString = ALLTRIM(lvValue)
			lcString = STRTRAN(lcString, "'", "&apos;")
			lcString = STRTRAN(lcString, '"', "&aquot;")
			lcString = STRTRAN(lcString, '>', "&gt;")
			lcString = STRTRAN(lcString, '<', "&lt;")
			lcString = STRTRAN(lcString, '&', "&amp;")

			*!*			lcString = ALLTRIM(lvValue)
			*!*			lcString = STRTRAN(lcString, "'", "_x0027_")
			*!*			lcString = STRTRAN(lcString, '"', "_x0022_")
			*!*			lcString = STRTRAN(lcString, '>', "_x003E_")
			*!*			lcString = STRTRAN(lcString, '<', "_x003C_")
			*!*			lcString = STRTRAN(lcString, '&', "_x0026_")
			*!*			lcString = STRTRAN(lcString, "[", "_x005B_")
			*!*			lcString = STRTRAN(lcString, "]", "_x005D_")
		Endcase
		Return lcString
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Takes an ADOM command object, and an XML updategram, and submits the updategram using the command object, and returns the resulting XML.
	*==============================================================================================
	Procedure submitxmlupdategram
		Lparameters oCommand, lcUpdateGram, lcMappingSchemaFile

		* -oCommand is a command object whose ActiveConnection property is already set
		* to a live connection object.
		* -lcUpdateGram is an XML updategram that complies to the SQL 2000 UpdateGram spec
		* - lcMapping Schema (optional) if a mapping schema is to be used to
		* to process this Update gram, its server realative path should be passed in here

		Local oCommand &&AS ADODB.Command
		Local oConnection &&AS ADODB.Connection
		Local oStreamIn &&AS ADODB.Stream
		Local oStreamOut &&AS ADODB.Stream

		#Define adExecuteStream 1024
		#Define adCRLF -1

		oStreamIn = CREATEOBJECT("ADODB.Stream")
		oStreamOut = CREATEOBJECT("ADODB.Stream")

		* Set the command dialect to XML.
		oCommand.Dialect = "{5d531cb2-e6ed-11d2-b252-00c04f681b71}"

		If !EMPTY(lcMappingSchemaFile)
			oCommand.Properties("Mapping Schema") = lcMappingSchemaFile
		Endif

		* Open the command stream and write our updategram to it.
		oStreamIn.Open()
		oStreamIn.WriteText(lcUpdateGram)
		oStreamIn.Position = 0
		oCommand.CommandStream = oStreamIn
		* Execute the command, open the return stream, and read the result.
		oStreamOut.Open()
		oStreamOut.LineSeparator = adCRLF
		oCommand.Properties("Output Stream").Value = oStreamOut
		oCommand.Execute(,,adExecuteStream)
		oStreamOut.Position = 0

		Return oStreamOut.ReadText()
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Generates the XSL used for transforming the XML generated by CreateCursorXML
	*==============================================================================================
	Procedure createcursorxsl
		Lpara taHeaders, tcTableTags, tlSortByColumn

		Local lcTableTags, lcFieldName
		Local lcOutput, lnFields

		If !EMPTY(tcTableTags)
			lcTableTags = tcTableTags
		Else
			lcTableTags = ""
		Endif

		lnFields = AFIELDS(laFieldList)

		* If an array of headers wasn't passed in, fill in an array with the field names
		If TYPE("taHeaders[1]") <> "C"
			Dimension taHeaders(lnFields)
			For i = 1 TO lnFields
				taHeaders[i] = PROPER(laFieldList[i,1])
			Endfor
		Endif

		lcOutput = THIS.cxslheader

		lcOutput = lcOutput + [<xsl:template match="/">] + CR
		lcOutput = lcOutput + [<xsl:for-each select="cursors/] + ALIAS() + [">] + CR

		lcOutput = lcOutput + REPLICATE(CHR(9),1) + [<TABLE] + lcTableTags + [>] + CR


		* Create the first line containing the field headers
		lcOutput = lcOutput + REPLICATE(CHR(9),3) + [<TR>] + CR
		For i = 1 TO lnFields
			lcFieldName = LOWER(laFieldList[i,1])
			If LOWER(RIGHT(lcFieldName, 3)) = "url" AND TYPE(LEFT(lcFieldName, LEN(lcFieldName) - 3)) <> "U"
				Loop
			Endif
			If tlSortByColumn
				lcOutput = lcOutput + REPLICATE(CHR(9),2) + [<TH onclick=']+ LOWER(ALIAS()) +[sort("] + lcFieldName + [")'><B>] + taHeaders[i] + [</B></TH>] + CR
			Else
				lcOutput = lcOutput + REPLICATE(CHR(9),2) + [<TD>] + taHeaders[i] + [</TD>] + CR
			Endif
		Endfor
		lcOutput = lcOutput + REPLICATE(CHR(9),3) + [</TR>] + CR


		lcOutput = lcOutput + REPLICATE(CHR(9),2) + [<xsl:for-each select="row" order-by="] + laFieldList[1,1] + [">] + CR
		lcOutput = lcOutput + REPLICATE(CHR(9),3) + [<TR>] + CR

		For i = 1 TO lnFields
			lcFieldName = LOWER(laFieldList[i,1])
			If LOWER(RIGHT(lcFieldName, 3)) = "url" AND TYPE(LEFT(lcFieldName, LEN(lcFieldName) - 3)) <> "U"
				Loop
			Endif
			If TYPE(lcFieldName + "url") <> "U"
				lcOutput = lcOutput + REPLICATE(CHR(9),4) + [<TD><a><xsl:attribute name="href"><xsl:value-of select="]+lcFieldName+[/@url"/></xsl:attribute><xsl:value-of select="] + lcFieldName + ["/></a></TD>] + CR
			Else
				lcOutput = lcOutput + REPLICATE(CHR(9),4) + [<TD><xsl:value-of select="] + lcFieldName + ["/></TD>] + CR
			Endif
		Endfor

		lcOutput = lcOutput + REPLICATE(CHR(9),3) + [</TR>] + CR
		lcOutput = lcOutput + REPLICATE(CHR(9),2) + [</xsl:for-each>] + CR
		lcOutput = lcOutput + REPLICATE(CHR(9),1) + [</TABLE>] + CR
		lcOutput = lcOutput + [</xsl:for-each>] + CR
		lcOutput = lcOutput + [</xsl:template>] + CR
		lcOutput = lcOutput + [</xsl:stylesheet>] + CR

		Return lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates the script that runs on the client to perform the XSL transformation to resort the table.
	*==============================================================================================
	Procedure createsortscripts
		Lpara tcCursorName
		
		Local lcOutput
		Local lcCursorName

		lcCursorName = IIF(!EMPTY(tcCursorName), LOWER(tcCursorName), LOWER(ALIAS()))

		lcOutput = ""
		lcOutput = lcOutput + [<SCRIPT for="window" event="onload">] + CR
		lcOutput = lcOutput + CHR(9) + lcCursorName + [target.innerHTML = ] + lcCursorName + [.transformNode(] + lcCursorName + [style.XMLDocument);] + CR
		lcOutput = lcOutput + [</SCRIPT>] + CR
		lcOutput = lcOutput + [<SCRIPT>] + CR
		lcOutput = lcOutput + CHR(9) + [function ] + lcCursorName + [sort(field)] + CR
		lcOutput = lcOutput + CHR(9) + [{] + CR
		lcOutput = lcOutput + CHR(9) + lcCursorName + [sortField = ] + lcCursorName + [style.selectSingleNode("//@order-by");] + CR
		lcOutput = lcOutput + CHR(9) + lcCursorName + [sortField.value = field;] + CR
		lcOutput = lcOutput + CHR(9) + lcCursorName + [target.innerHTML = ] + lcCursorName + [.transformNode(] + lcCursorName + [style.XMLDocument);] + CR
		lcOutput = lcOutput + CHR(9) + [}] + CR
		lcOutput = lcOutput + [</SCRIPT>] + CR
		Return lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Creates an XML document for the current alias, and an XSL document that can be used to rtansform that document into an HTML table.
	*==============================================================================================
	Procedure xmltable
		Lpara taHeaders, tcTableTags

		Local lcOutput

		lcOutput = ""

		If EMPTY(tcTableTags)
			tcTableTags = [ BORDER="1" CELLSPACING="0" ]
		Endif

		lcOutput = THIS.createsortscripts(ALIAS()) + CR

		lcOutput = lcOutput + [<xml id="] + LOWER(ALIAS()) + [style" >] + CR
		lcOutput = lcOutput + THIS.createcursorxsl(@taHeaders, tcTableTags, .T.) + CR
		lcOutput = lcOutput + [</xml>] + CR + CR

		lcOutput = lcOutput + [<xml id="] + LOWER(ALIAS()) + [">] + CR
		lcOutput = lcOutput + CHR(9) + [<cursors>] + CR
		lcOutput = lcOutput + THIS.CreateCursorXML(ALIAS(),,2) + CR
		lcOutput = lcOutput + CHR(9) + [</cursors>] + CR
		lcOutput = lcOutput + [</xml>] + CR + CR

		lcOutput = lcOutput + [<DIV id="] + LOWER(ALIAS()) + [target"></DIV>] + CR

		Return lcOutput
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Simiilar a CursorToAdoXml pero solo genera la porcion de datos: <row ../><row ../>
	*==============================================================================================
	Procedure CursorToAdoXmlRows
		* Adaptada de CursorToAdoXml, eliminado el header y schema de ADO
		* y corrigiendo algunas transformaciones (ej. fecha vacia)
		* Genera en la forma <row ../><row ../>

		Local lnF, lcOldDate, lnOldHours, lcOldCentury, lcXML, lnFields, lcT, lcType, lcName
		Local loSB

		This.lerror = .F.
		This.cerrormsg = ""

		lnFields = AFIELDS(laFields)
		For lnF=1 TO lnFields
			laFields[lnF,1] = LOWER(laFields[lnF,1])
		Endfor

		loSB = CreateObject("cStringBuilder")

		*** And now we can add the actual records
		*** this is a single XML row with multiple attributes
		With loSB
			Scan
				.Append([<row ])

				For lnF=1 TO lnFields
					lcName = laFields[lnF,1]
					.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5], laFields[lnF,3], laFields[lnF,4]))
				EndFor

				.Append("/>")
				.Append(chr(13))
				.Append(chr(10))
			EndScan
			lcXML = .GetString()
		EndWith
		loSB = Null

		Return lcXML
	EndProc
	*==============================================================================================

	*==============================================================================================
	*-- De un cursor fox con cambios pendientes, genera XML tipo recordset ADO c/cambios.
	*==============================================================================================
	Procedure CursorToAdoXmlUpda
		Lparameter llSkipNoModi

		* Modificacion de CursorToAdoXml
		* A partir de un cursor con cambios pendientes (buffer de tabla)
		* genera el XML correspondiente a un RS ADO con cambios pendientes
		* (bloques rs:update, rs:insert, rs:delete)
		* Parametros:
		* llSkipNoModi [OPC]: en True no incluye los regs. no modificados

		Local lcFilter,lcName, lcFldState, lcOldDeleted, lcXML
		Local lnFields
		Local loSB

		*** Must handle date formatting to force YMD ANSI format
		lcOldDeleted = SET("DELETED")
		This.lerror = .F.
		This.cerrormsg = ""

		loSB = CreateObject("cStringBuilder")

		With loSB
			*** Standard ADO XML header - updatable
			*** Standard ADO XML header - always the same
			.Append([<xml xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:rs='urn:schemas-microsoft-com:rowset'])
			.Append(CRLF)
			.Append([	xmlns:z='#RowsetSchema'>])
			.Append(CRLF)
			.Append(This.CursorToAdoXmlSchema(.T.))
			.Append([<rs:data>])
			.Append(CRLF)
		
			lnFields = AFIELDS(laFields)

			*-- iter: registros modificados o sin cambios
			Set DELETED ON
			Scan
				lcFldState = GetFldState(-1)
				If lcFldState>'2'  && empiezan los nuevos
					Exit
				EndIf
				
				*-- analiza si hubo cambios
				If Empty(Strtran(lcFldState,'1',''))
					*-- sin cambios: si no incluye saltea
					If llSkipNoModi
						Loop
					EndIf
					
					*-- graba registro sin cambios
					.Append([<z:row ])
					For lnF=1 TO lnFields
						lcName = Lower(laFields[lnF,1])
						.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
					EndFor
					.Append([/>])
					.Append(CRLF)
				Else
					*-- graba bloque <rs:original>
					.Append([<rs:update>])
					.Append(CRLF)
					.Append([<rs:original><z:row ])
					For lnF=1 TO lnFields
						lcName = Lower(laFields[lnF,1])
						.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],OldVal(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
					EndFor
					.Append([/></rs:original>])
					.Append(CRLF)

					*-- graba bloque de modificaciones
					.Append([<z:row ])
					For lnF=1 TO lnFields
						If Substr(lcFldState,lnF+1,1)#'1'  && solo campos modif.
							lcName = Lower(laFields[lnF,1])
							.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
						EndIf
					EndFor
					.Append([/>])
					.Append(CRLF)
					.Append([</rs:update>])
					.Append(CRLF)
				EndIf
			EndScan
			
			*-- agrega bloque registros nuevos
			If not Eof()
				.Append([<rs:insert>])
				.Append(CRLF)
				*-- iter: registros nuevos
				Scan Rest
					.Append([<z:row ])
					For lnF=1 TO lnFields
						lcName = Lower(laFields[lnF,1])
						.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
					EndFor
					.Append([/>])
					.Append(CRLF)
				EndScan
				.Append([</rs:insert>])
				.Append(CRLF)
			EndIf

			*-- agrega bloque registros eliminados
			Set DELETED OFF
			Locate For Deleted()
			If Found()
				.Append([<rs:delete>])
				.Append(CRLF)
				*-- iter: registros nuevos
				Scan Rest For Deleted()
					lcFldState = GetFldState(-1)
					If lcFldState<>'2'  && sólo me interesan los que fueron recientemente deleteados
						Loop
					EndIf
					.Append([<z:row ])
					For lnF=1 TO lnFields
						lcName = Lower(laFields[lnF,1])
						.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
					EndFor
					.Append([/>])
					.Append(CRLF)
				EndScan
				.Append([</rs:delete>])
				.Append(CRLF)
			EndIf

			*** Finish up the XML doc
			.Append([</rs:data>])
			.Append(CRLF)
			.Append([</xml>])
			.Append(CRLF)
			
			lcXML = .GetString()
		EndWith
		loSB = Null

		Set DELETED &lcOldDeleted

		Return lcXML
	EndProc
	*==============================================================================================

	*==============================================================================================
	*-- De un cursor fox con cambios pendientes, genera XML tipo recordset ADO c/ campo 'updastate'
	*   El campo 'updastate' toma valores 'I'nserted,'U'pdated,'D'eleted,'N'o changes
	*==============================================================================================
	Procedure CursorToAdoXmlUpda2
		Lparameter llSkipNoModi

		* Modificacion de CursorToAdoXml
		* A partir de un cursor con cambios pendientes (buffer de tabla)
		* genera el XML correspondiente a un RS ADO con cambios pendientes
		* (bloques rs:update, rs:insert, rs:delete)
		* Parametros:
		* llSkipNoModi [OPC]: en True no incluye los regs. no modificados
		Local lnF, lcOldDate, lnOldHours, lcOldCentury, lcXML, lnFields, lcT, lcType, lcName
		Local lcOldDeleted, lcFldState, lcUpdaState
		Local loSB

		lcOldDeleted = Set("DELETED")
		This.lerror = .F.
		This.cerrormsg = ""

		loSB = CreateObject("cStringBuilder")
		With loSB
			*** Standard ADO XML header
			.Append([<xml xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:rs='urn:schemas-microsoft-com:rowset'])
			.Append(CRLF)
			.Append([	xmlns:z='#RowsetSchema'>])
			.Append(CRLF)
			.Append(This.CursorToAdoXmlSchema( .F., .T.))
			.Append([<rs:data>])
			.Append(CRLF)
			
			lnFields = Afields(laFields)

			*** And now we can add the actual records
			*** this is a single XML row with multiple attributes
			Set Deleted Off
			Scan
				*-- analiza estado, obtiene updastate
				lcFldState = Getfldstate(-1)
				If lcFldState>'2'	&& es registro nuevo
					If Deleted()
						Loop  		&& agregado y eliminado: saltea
					Endif
					lcUpdaState = 'I'
				Else				&& es registro existente
					lcUpdaState = Iif(Deleted(),'D',;
					Iif(Empty(Strtran(lcFldState,'1','')),'N','U'))
					If lcUpdaState = 'N' and llSkipNoModi
						Loop
					Endif
				EndIf 

				*-- genera XML del registro
				.Append([<z:row ])

				For lnF=1 To lnFields
					lcName = Lower(laFields[lnF,1])
					.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
				EndFor
			
				.Append(This.FoxValueToAdoXml('updastate', 'C',lcUpdaState,.f.,1,0))
				.Append("/>")
				.Append(CRLF)
			Endscan
			Set Deleted &lcOldDeleted

			*** Finish up the XML doc
			.Append([</rs:data>])
			.Append(CRLF)
			.Append([</xml>])
			.Append(CRLF)
		
			lcXML = .GetString()
		EndWith
		loSB = Null

		Return lcXML
	EndProc
	*==============================================================================================

	*==============================================================================================
	*-- Convierte un valor Fox (con su tipo) en string adecuado para XML de ADO
	*==============================================================================================
	Procedure FoxValueToAdoXml
		Lparameters lcName, lcType, lvValue, llMayBeNull, lnPrecision, lnScale
		Local lcMask, lcT, lnDecimal

		Do Case
		Case IsNull(lvValue)
			lcT = Null

		Case lcType="C" OR lcType = "M"
			lcT = Rtrim(lvValue)
			lcT = StrTran(lcT,"&","&amp;")
			lcT = StrTran(lcT,"#","&#x23;")
*			lcT = StrTran(lcT,"&","&#x26;")
			lcT = StrTran(lcT,"'","&#x27;")
			lcT = StrTran(lcT,"<","&#x3c;")
			lcT = StrTran(lcT,">","&#x3e;")
			lcT = StrTran(lcT,Chr(0),"&#x00;")
		Case lcType = "L"
			lcT = Iif( lvValue, "True", "False")
		Case lcType = "Y"
			lcT = Ltrim(Str(lvValue,15,4))
		Case lcType = "D"
			If Empty(lvValue)
				lcT = Null
			Else
				lcT = Dtos(lvValue)
				lcT = Substr(lcT,1,4)+'-'+Substr(lcT,5,2)+'-'+Substr(lcT,7,2)
			Endif
		Case lcType = "T"
			If Empty(lvValue)
				If not llMayBeNull
					Error "Fecha vacía en campo que no admite nulos: " + lcName
				Else
					lcT = Null
				Endif
			Else
				lcT = Ttoc(lvValue,1)
				lcT = Substr(lcT,1,4)+'-'+Substr(lcT,5,2)+'-'+Substr(lcT,7,2);
					+'T'+Substr(lcT,9,2)+':'+Substr(lcT,11,2)+':'+Substr(lcT,13,2)
			Endif
		Case lcType = "N"
			lcMask = "@B " + Replicate("9", lnPrecision-lnScale) + Iif(lnScale<=0,"","." + Replicate("9", lnScale))

			*--------------------------------------------------------------------------------
			*--	Modificacion realizada para poder ingresar un número de decimales variable ...
			*-- Cod Viejo ->>  lcT = Alltrim(Transform(lvValue, lcMask))
			lnDecimal = Set("Decimals")
			Set Decimals To lnScale
			lcT = Alltrim(Transform(lvValue, lcMask))
			Set Decimals To lnDecimal
			*--------------------------------------------------------------------------------
		Otherwise
			lcT = Transform( lvValue )
		Endcase

		If IsNull(lcT)
			Return ''   && no incluir el campo en el XML
		Endif
		Return lcName + "='" + lcT + "' "
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Arma esquema de XML (ADO) en base al cursor actualmente seleccionado
	*==============================================================================================
	Procedure CursorToAdoXmlSchema
		* Arma seccion <s:Schema> del XML de un recordset ADO
		* a partir del cursor actualmente seleccionado
		* llUpdateable: true si es XML con updates
		* llUpdaState:  true si se incluye campo UpdaState (no es XML con updates)
		* Ver info adicional en
		* http://msdn.microsoft.com/library/en-us/ado270/htm/mdconschemasection.asp
		
		Lparameters llUpdateable, llUpdaState

		Local lcXML, laFields[1,5], lnF, lnFields, lcType, lcSeqNum, lcT

		lcXML = [<s:Schema id='RowsetSchema'>] + CRLF + ;
			[	<s:ElementType Name='row' content='eltOnly'] + ;
			IIF(llUpdateable,[ rs:updatable='true'],[]) + [>] + CRLF

		lnFields = Afields(laFields)
		
		*** Now add the actual field type information attributes
		For lnF=1 To lnFields
			lcType = laFields[lnF,2]
			lcSeqNum = Trans(lnF)
			Do Case
			Case lcType = "C"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + lcSeqNum + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='string' dt:maxLength=']+TRANSFORM(laFields[lnF,3])+[' rs:fixedlength='true'] 
			Case lcType = "M"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1])  + [' rs:number='] + lcSeqNum + [' rs:maydefer='true' rs:writeunknown='true'>] + CRLF + ;
				    [  <s:datatype dt:type='string' dt:maxLength=']+Alltrim(str(XML_SCHEMA_MEMOSIZE))+ [' rs:long='true']
				*	[		<s:datatype dt:type='string' dt:maxLength='4' rs:long='true'] 
				*   [		<s:datatype dt:type='string' dt:maxLength='XML_SCHEMA_MEMOSIZE' rs:long='true']

			Case lcType = "N"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + lcSeqNum + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='number' dt:maxLength='19' rs:scale=']+ TRANSF(laFields[lnF,4])	+ [' rs:precision='] + Transform(laFields[lnF,3]-1) + [' rs:fixedlength='true']
			Case lcType = "L"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + lcSeqNum + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='boolean' dt:maxLength='2' rs:fixedlength='true'] 
			Case lcType = "D"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + lcSeqNum + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='date' dt:maxLength='6' rs:fixedlength='true'] 
			Case lcType = "T"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + lcSeqNum + [' rs:writeunknown='true'>] + CRLF +;
					[		<s:datatype dt:type='dateTime' dt:maxLength='16' rs:scale='0' rs:precision='19' rs:fixedlength='true'] 

				*** Special Types
			Case lcType = "I"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + TRANS(lnF) + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='int' dt:maxLength='4' rs:precision='10' rs:fixedlength='true'] 
			Case lcType = "Y"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number=']+ trans(lnF) + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='number' rs:dbtype='currency' dt:maxLength='8' rs:precision='19' rs:fixedlength='true'] 
			Case lcType = "F"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + trans(lnF) + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='number' dt:maxLength='19' rs:scale='5' rs:precision='8' rs:fixedlength='true'] 
			Case lcType = "B"
				lcT = ;
					[ name='] + Lower(laFields[lnF,1]) + [' rs:number='] + trans(lnF) + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='float' dt:maxLength='8' rs:precision='15' rs:fixedlength='true']

			Otherwise
				*** skip other fields for now
				*** only General
			Endcase

			lcXML = lcXML + [		<s:AttributeType] + lcT + [ rs:maybenull='];
				+ Iif(laFields[lnF,5],[true],[false]) + ['/></s:AttributeType>] + CRLF

		Endfor
		If llUpdaState
			lcXML = lcXML +  [		<s:AttributeType name='updastate' rs:number='] + Trans(lnFields+1) + [' rs:writeunknown='true'>] + CRLF + ;
					[		<s:datatype dt:type='string' dt:maxLength='1' rs:fixedlength='true'] + ;
					[ rs:maybenull='false'/></s:AttributeType>] + CRLF
		EndIf 
		Return lcXML + [		<s:extends type='rs:rowbase' />] + CRLF +;
			[	</s:ElementType>] + CRLF +;
			[</s:Schema>] + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Arma esquema de XML (VFP) en base al cursor actualmente seleccionado
	*==============================================================================================
	Procedure CursorToVfpXmlSchema
		* Arma seccion <Schema> del XML compatible con CursorToXML / XMLToCursor
		* a partir del cursor actualmente seleccionado

		Local lcXML, laFields[1,5], lnF, lnFields, lcType, lcAttr, lcElem, ln1, ln2

		lcXml = [<xsd:schema id="VFPData" xmlns:xsd="http://www.w3.org/2001/XMLSchema"] + CRLF;
				+[ xmlns:msdata="urn:schemas-microsoft-com:xml-msdata">] + CRLF;
				+[<xsd:element name="VFPData" msdata:lsDataSet="true">] + CRLF;
				+[<xsd:complexType>] + CRLF;
				+[<xsd:choice maxOccurs="unbounded">] + CRLF;
				+[<xsd:element name="row" minOccurs="1" maxOccurs="unbounded">] + CRLF;
				+[<xsd:complexType>] + CRLF

		*** Now add the Field name attribute types
		lnFields = AFIELDS(laFields)

		lcXML = lcXML + [		<xsd:extends type='xsd:rowbase'/>] + CRLF

		*** Now add the actual field type information attributes
		For lnF=1 TO lnFields
			lcType = laFields[lnF,2]
			lcAttr = ""
			lcElem = ""
			Do CASE
			Case lcType = "C"
				ln1 = laFields[lnF,3]
				lcElem = [<xsd:simpleType>] + CRLF;
						+[<xsd:restriction base="xsd:string">] + CRLF;
						+[<xsd:maxLength value="]+Transform(ln1)+[" />] + CRLF;
						+[</xsd:restriction>] + CRLF;
						+[</xsd:simpleType>] + CRLF

			Case lcType = "I"
				lcAttr = [type="xsd:int"]
				
			Case lcType = "L"
				lcAttr = [type="xsd:boolean"]

			Case lcType = "D"
				* NOTA: si viene de SQL, lo debe recibir como datetime.
				* Posteriormente, al incorporarlo al cursor original, lo trunca a date.
				* lcAttr = [type="xsd:date"]
				lcAttr = [type="xsd:dateTime"]

			Case lcType = "T"
				lcAttr = [type="xsd:dateTime"]

			Case lcType = "Y"
				ln1 = 19
				ln2 = 4
				lcElem = [<xsd:simpleType>] + CRLF;
						+[<xsd:restriction base="xsd:decimal">] + CRLF;
						+[<xsd:totalDigits value="]+Transform(ln1)+[" />] + CRLF;
						+[<xsd:fractionDigits value="]+Transform(ln2)+[" />] + CRLF;
						+[</xsd:restriction>] + CRLF;
						+[</xsd:simpleType>] + CRLF

			Case lcType $ "NF"
				ln1 = laFields[lnF,3]
				ln2 = laFields[lnF,4]
				lcElem = [<xsd:simpleType>] + CRLF;
						+[<xsd:restriction base="xsd:decimal">] + CRLF;
						+[<xsd:totalDigits value="]+Transform(ln1)+[" />] + CRLF;
						+[<xsd:fractionDigits value="]+Transform(ln2)+[" />] + CRLF;
						+[</xsd:restriction>] + CRLF;
						+[</xsd:simpleType>] + CRLF

			Case lcType = "M"
				ln1 = 0x7FFFFFFF     && max. size Memo = 2147483647
				lcElem = [<xsd:simpleType>] + CRLF;
						+[<xsd:restriction base="xsd:string">] + CRLF;
						+[<xsd:maxLength value="]+Transform(ln1)+[" />] + CRLF;
						+[</xsd:restriction>] + CRLF;
						+[</xsd:simpleType>] + CRLF

			Case lcType = "B"
				lcAttr = [type="xsd:double"]

			Otherwise
				*** skip other fields for now
				*** only General
			Endcase

			lcXML = lcXML;
				+[<xsd:attribute name="]+Lower(laFields[lnF,1])+[" ]+lcAttr+[ use="];
				+Iif(laFields[lnF,5],[optional],[required])+["];
				+Iif(Empty(lcElem),[ />],[>]+CRLF;
				+lcElem+CRLF;
				+[</xsd:attribute>])+CRLF;

		Endfor

		Return lcXML ;
				+[</xsd:complexType>] + CRLF;
				+[</xsd:element>] + CRLF;
				+[</xsd:choice>] + CRLF;
				+[</xsd:complexType>] + CRLF;
				+[</xsd:element>] + CRLF;
				+[</xsd:schema>] + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	*-- Traduce Rs a XML con campos como elementos
	*==============================================================================================
	Procedure rstoxmlelem
		Lparameters loRS, lcName

		Local lcXML, loRS, loField
		Local loSB

		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append("<")
			.Append(lcName)
			.Append(">")
			.Append(Chr(13))

			loRS.MoveFirst
			Do While Not loRS.EOF
				.Append("<row>")
				.Append(Chr(13))
				For Each loField In loRS.Fields
					.Append("<")
					.Append(loField.Name)
					.Append(">")
					.Append(Rtrim(Transform(loField.Value)))
					.Append("</")
					.Append(loField.Name)
					.Append(">")
				Next
				.Append(Chr(13))
				.Append("</row>")
				.Append(Chr(13))
				loRS.MoveNext
			EndDo
			.Append("</")
			.Append(lcName)
			.Append(">")
			.Append(Chr(13))

			lcXML = .GetString()
		EndWith
		loSB = Null
		
		Return lcXML
	EndProc
	*==============================================================================================

	*==============================================================================================
	Procedure ParseXMLToObject
		Lparameter loXMLObject, loObject
		Local lnSize, lnF, loObject, lcField, lcType, lnProperties, loProperty,laProperties[1]
		Local lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec
		Local lcXMLField, lcValue

		If ISNULL(loXMLObject)
			This.cerrormsg = "No data provided for element"
			Return .NULL.
		Endif
		If VARTYPE(loObject) # "O"
			This.cerrormsg = "No input object provided"
			Return .NULL.
		Endif

		*** Walk the object and then pull properties
		*** from the XML to repopulate it
		lnProperties = AMEMBERS(laProperties,loObject)

		lnF=0
		For lnF=1 TO lnProperties
			*** Get field name and type info
			lcField = lower(laProperties[lnF])
			If THIS.lstriptypeprefix
				lcXMLField = SUBSTR(lcField,2)
			Else
				lcXMLField = lcField
			Endif
			lcType = TYPE("loObject." + lcField)

			*** Retrieve the XML node for the item
			loProperty = loXMLObject.SelectSingleNode(lcXMLField)
			If ISNULL(loProperty)
				Loop
			Endif
			lcValue = loProperty.TEXT

			Do CASE
				*** Arrays only support object arrays
				*** Object must already exist in first element
			Case THIS.lrecurseobjects AND ;
					TYPE("ALEN(loObject." + lcField + ")") == "N"
				Dimension laArray[1]
				laArray[1] = EVAL("loObject." + lcField + "[1]")
				This.parsexmltoarray(loProperty,@laArray)
				Acopy(laArray,loObject.&lcField)
				*!*	         ELSE
				*!*	            loObject.&lcField = "(Array)"
				*!*	         ENDIF
			Case lcType $ "CM"
				*loObject.&lcField =  STRTRAN(lcValue,"&#00;",CHR(0))
				Store STRTRAN(lcValue,"&#00;",CHR(0)) TO ("loObject." + lcField)
			Case lcType $ "NIFY"
				*loObject.&lcField = VAL(lcValue)
				Store VAL(lcValue) TO ("loObject." + lcField)
			Case lcType = "T"
				lnYear = VAL(SUBSTR(lvValue, 1, 4))
				lnMonth = VAL(SUBSTR(lvValue, 6, 2))
				lnDay = VAL(SUBSTR(lvValue, 9, 2))
				If lnYear=0 and lnMonth=0 and lnDay=0
					loObject.&lcField = {// ::}
				Else
					lnHours = VAL(SUBSTR(lvValue, 12, 2))
					lnMin = VAL(SUBSTR(lvValue, 15, 2))
					lnSec = VAL(SUBSTR(lvValue, 18, 2))
					loObject.&lcField = Datetime(lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec)
				Endif
			Case lcType = "D"
				lnYear = VAL(SUBSTR(lvValue, 1, 4))
				lnMonth = VAL(SUBSTR(lvValue, 6, 2))
				lnDay = VAL(SUBSTR(lvValue, 9, 2))
				If lnYear=0 and lnMonth=0 and lnDay=0
					loObject.&lcField = {//}
				Else
					loObject.&lcField =  DATE(lnYear, lnMonth, lnDay)
				Endif
			Case lcType = "L"
				If lcValue = "1" or lcValue = "True"
					Store .T. TO ("loObject." + lcField)
				Else
					Store .F. TO ("loObject." + lcField)
				Endif
			Case THIS.lrecurseobjects and lcType = "O"
				This.ParseXMLToObject(loProperty, EVAL("loObject." + lcField) )
			Otherwise
				*** If we have an object
				loObject.&lcField = .NULL.
				Store .NULL. TO ("loObject." + lcField)
				*** OTHERWISE  && Do nothing
			Endcase
		Endfor


		Return loObject
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure CreateObjectXML
		Lparameter loObject, lcName, lnIndent, lcSchema
		Local lcOutput, lnF, lnCount, laFields(1), lcField, lcType, lcOldDate, lnOldHours, lcOldCentury, lcOldMark
		Local lcSchma, lvValue, lcDispField, lcT, lcTemp
		
		External ARRAY la_array

		If EMPTY(lcSchema)
			lcSchma = ""
		Endif

		lcOutput = REPLICATE(CHR(9),lnIndent) + [<] + lcName + ;
			IIF(!EMPTY(lcSchema),[ xmlns="lnF-schema:] + lcSchema  +["],[]) +[>] + CRLF

		lnCount = AMEMBERS(laFields, loObject)

		For lnF=1 TO lnCount
			lcField = LOWER(laFields[lnF])

			*** Handle property exclusions
			If AT("," + lcField + ",","," + THIS.cpropertyexclusionlist + ",")>0
				Loop
			Endif

			*** Get single type and field values
			lcType = TYPE("loObject."+lcField)
			lvValue =  EVAL("loObject."+lcField)

			If THIS.lstriptypeprefix
				lcDispField = SUBSTR(lcField,2)
			Else
				lcDispField = lcField
			Endif

			Do CASE
				*** Funky check for array (Aaargh, I hate this slow code!!!!
			Case TYPE([ALEN(loObject.] + lcField + [)]) = "N"
				If THIS.lrecurseobjects
					Dimension la_array[1]
					Acopy(loObject.&lcField,la_array)
					lcOutput = lcOutput + THIS.createarrayxml(@la_array,lcDispField,,lnIndent+1)
				Else
					lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent + 1) + "<" + lcDispField + ">(array)</" + lcDispField + ">" + CRLF
				Endif
			Case ISNULL(lvValue)
				If THIS.lskipemptyelements
					Loop
				Endif
				lcOutput = lcOutput +  REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">NULL</"+lcDispField+">" + CRLF
			Case lcType = "C"
				If EMPTY(lvValue) AND THIS.lskipemptyelements
					Loop
				Endif
				If "&" $ lvValue
					lvValue = STRTRAN(TRIM(lvValue),"&","&amp;")
				Endif
				If  ">" $ lvValue
					lvValue = STRTRAN(lvValue,">","&gt;")
				Endif
				If "<" $ lvValue
					lvValue = STRTRAN(lvValue, "<", "&lt;")
				Endif
				lcOutput = lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">" + ;
					TRIM(lvValue) +"</"+lcDispField+">" + CRLF
				Loop
				*!*	         IF CHR(13) $ lvValue OR  ">" $ lvValue OR "<" $ lvValue OR "&" $ lvValue
				*!*	            lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent + 1) + "<" + lcDispField + "><![CDATA[" +;
				*!*	               ALLTRIM(lvValue) + "]]></" + lcDispField + ">" + CRLF
				*!*	            *        ALLTRIM( lvValue),CHR(0),"&#00")) + "]]></" + lcDispField + ">" + CRLF
				*!*	         ELSE
				*!*	            lcOutput = lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">" + ;
				*!*	               ALLTRIM(lvValue) +"</"+lcDispField+">" + CRLF
				*!*	         ENDIF
			Case lcType = "D"
				If EMPTY(lvValue)
					If THIS.lskipemptyelements
						Loop
					Endif
					lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + "></"+lcDispField+">" + CRLF
				Else
					lcT = Dtos(lvValue)
					lcT = Substr(lcT,1,4)+'-'+Substr(lcT,5,2)+'-'+Substr(lcT,7,2)
					lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">"  + lcT + "</"+lcDispField+">" + CRLF
				Endif
			Case lcType = "T"
				If EMPTY(lvValue)
					If THIS.lskipemptyelements
						Loop
					Endif
					lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + "></"+lcDispField+">" + CRLF
				Else
					lcT = Ttoc(lvValue,1)
					lcT = Substr(lcT,1,4)+'-'+Substr(lcT,5,2)+'-'+Substr(lcT,7,2);
						+'T'+Substr(lcT,9,2)+':'+Substr(lcT,11,2)+':'+Substr(lcT,13,2)
					lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">"  + lcT + "</"+lcDispField+">" + CRLF
				Endif
			Case lcType = "L"
				lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent + 1) + "<" + lcDispField + ">" +;
					IIF( lvValue, "1","0") + "</" + lcDispField + ">" + CRLF

			Case lcType = "O"
				If THIS.lrecurseobjects
					*** The following *MUST* be separate line or else VFP gets confused
					*** in the recursion levels and generates invalid fields
					lcTemp= THIS.CreateObjectXML( lvValue,lcDispField,lnIndent+1)
					lcOutput = lcOutput + lcTemp
				Else
					lcOutput = lcOutput + REPLICATE(CHR(9),lnIndent+1) + "<" +lcDispField + ">(Object)</"+lcDispField+">" + CRLF
				Endif
			Case lcType = "U"
				lcOutput = lcOutput +  REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">NULL</"+lcDispField+">" + CRLF
			Otherwise
				lcOutput =  lcOutput  + REPLICATE(CHR(9),lnIndent+ 1) + "<" +lcDispField + ">"  + TRANSFORM(lvValue) + "</"+lcDispField+">" + CRLF
			Endcase
		Endfor

		Return lcOutput + ;
			REPLICATE(CHR(9),lnIndent) + "</" + lcName + ">" + CRLF
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure CursorToADOXML
		Local lnF, lcOldDate, lnOldHours, lcOldCentury, lcXML, lnFields, lcT, lcType, lcName
		Local loSB

		This.lerror = .F.
		This.cerrormsg = ""

		loSB = CreateObject("cStringBuilder")
		With loSB
			*** Standard ADO XML header - always the same
			.Append([<xml xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882'])
			.Append(CRLF)
			.Append([	xmlns:rs='urn:schemas-microsoft-com:rowset'])
			.Append(CRLF)
			.Append([	xmlns:z='#RowsetSchema'>])
			.Append(CRLF)
			.Append(This.CursorToAdoXmlSchema(.F.))
			.Append([<rs:data>])
			.Append(CRLF)

			lnFields = AFields(laFields)

			*** And now we can add the actual records
			*** this is a single XML row with multiple attributes
			Scan
				.Append([<z:row ])

				For lnF = 1 To lnFields
					lcName = Lower(laFields[lnF,1])
					.Append(This.FoxValueToAdoXml(lcName, laFields[lnF,2],Evaluate(lcName),laFields[lnF,5],laFields[lnF,3],laFields[lnF,4]))
				EndFor
				.Append("/>")
				.Append(CRLF)
			EndScan
			
			*** Finish up the XML doc
			.Append([</rs:data>])
			.Append(CRLF)
			.Append([</xml>])
			.Append(CRLF)
			
			lcXML = .GetString()
		EndWith
		loSB = Null
		
		Return lcXML
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure buildcursorfromadoxml
		Lparameter loDataStructure, lcAlias
		* {JMM} Modificado: ignorar campos con atrib. 'rs:hidden="true"'
		*       (info claves, etc)

		Local lnF, lnSize, laFields(1), ln, loField, loFields
		Local loAttributes,lcType,loDBType,lcDBType, lo, loPrecision, loScale
		Local lnCount

		If !ISNULL(loDataStructure)
			If loDataStructure.ChildNodes.Length = 0
				This.cerrormsg = "No rows available"
				This.lerror = .T.
				Return .F.
			Endif

			loFields = loDataStructure.SelectNodes(".//s:AttributeType")
			lnSize = loFields.Length
			Dimension laFields[lnSize,5]
			lnF=0
			lnCount = 0
			For ln=0 to loFields.length-1
				loField = loFields.item( ln)
				lo = loField.Attributes.GetNamedItem("rs:hidden")
				If Not ISNULL(lo) and lo.Text = "true"   && {JMM} Ignorar
					Loop
				Endif
				loAttributes = loField.ChildNodes(0).Attributes
				lo = loAttributes.GetNamedItem("rs:hidden")
				If Not ISNULL(lo) and lo.Text = "true"   && {JMM} Ignorar
					Loop
				Endif
				lnF = lnF + 1
				laFields[lnF,1] = loField.Attributes.GetNamedItem("name").TEXT
				lcType = loAttributes.GetNamedItem("dt:type").TEXT
				loDBType = loAttributes.GetNamedItem("rs:dbtype")
				lcDBType = IIF(!ISNULL(loDBType), loDBType.TEXT, "")
				laFields[lnF,2] = THIS.adoxmltypetofoxtype(lcType, lcDBType)
				laFields[lnF,3] = INT(VAL(loAttributes.GetNamedItem("dt:maxLength").TEXT))
				lo = Nvl(loField.Attributes.GetNamedItem("rs:nullable"),;
					loAttributes.GetNamedItem("rs:maybenull"))
				laFields[lnF,5] = not IsNull(lo) and lo.TEXT == 'true'

				If laFields[lnF,2] = "N"
					*{jmm} corregido: conversion de 'numeric'
					loPrecision = loAttributes.GetNamedItem("rs:precision")
					loScale = loAttributes.GetNamedItem("rs:scale")
					If !ISNULL(loPrecision) AND !ISNULL(loScale)
						laFields[lnF,4] = VAL(loScale.TEXT)
						laFields[lnF,3] = VAL(loPrecision.TEXT) + 1
					Endif
				Else
					laFields[lnF,4] = 0
				Endif

				* For some reason, bit, or boolean types show a length of 2, so override it
				If laFields[lnF,2] = "L"
					laFields[lnF,3] = 1
				Endif
				* For floats, put in VFP's float lengths
				If laFields[lnF,2] = "B"
					laFields[lnF,3] = 8
					laFields[lnF,4] = 2
				Endif

				* Numeric types that come from money fields show a huge precision. Just 0 it.
				If laFields[lnF,4] >= laFields[lnF,3]
					laFields[lnF,4] = 0
				Endif

				*** Must check for memos by checking size
*				If laFields[lnF,2] = "C" and laFields[lnF,3] = 2147483647

			    If laFields[lnF,2] = "C" and laFields[lnF,3] > 254 And laFields[lnF,3] <= XML_SCHEMA_MEMOSIZE
					laFields[lnF,2] = "M"
					laFields[lnF,3] = "4"
				Endif
			Endfor
			Dimension laFields[lnF,5]  && elimino elementos vacios

			Create CURSOR (lcAlias) FROM ARRAY laFields
		Else
			Sele (lcAlias)
		Endif

		Store Null to loField, loFields, loAttributes,loDBType,lcDBType, lo, loPrecision, loScale

		Return .T.
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure ParseAdoXmlToCursor( loBase)
		* Implementación que utiliza XMLToCursor (requiere VFP 7)
		* Recibe el NODO BASE de la coleccion de rows (XML)
		* y el cursor donde cargarlas en el area activa

		Local ln1, ln2, lc, lcXml, lcAlias
		Local loAttr
		Local loSB
		
		lcAlias = Alias()
		lcXml = loBase.xml
		ln1 = At('<row ',lcXml)
		ln2 = Rat('</',lcXml)
		If ln1 > 0 and ln2 > 0
			lcXml = Substr(lcXml,ln1,ln2-ln1)
		EndIf
		
		loSB = CreateObject("cStringBuilder")
		With loSB
			.Append('<VFPData>')
			.Append(CRLF)
			.Append(This.CursorToVfpXmlSchema())
			.Append(lcXml)
			.Append(CRLF)
			.Append('</VFPData>')
			.Append(CRLF)

			lcXml = .GetString()
		EndWith
		loSB = Null
		
		XMLToCursor(lcXml,"wk_Parse",2048)
		Select (lcAlias)
		Append From (Dbf("wk_Parse"))
		USE in wk_Parse

		Return .T.
	EndProc 
	*==============================================================================================

	*==============================================================================================
	Procedure ParseAdoXmlToCursorOld( loRows)
		* Código anterior, compatible con VFP6, todo en código fuente VFP
		* (no utiliza XMLToCursor)
		* Recibe una coleccion de rows (XML)
		* y el cursor donde cargarlas en el area activa

		Local lcType, lcField, loRow, lvValue
		Local lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec, ln, lnA
		Local loAttr

		If loRows.length > 0 Then
			For ln = 0 to loRows.length-1
				loRow = loRows.item(ln)
				Append BLANK
				For lnA = 0 to loRow.Attributes.length-1
					loAttr = loRow.Attributes.item(lnA)
					If Fsize(loAttr.name) # 0   && si existe el campo
						lcField = loAttr.name
						lvValue = loAttr.text
						lcType = Type(lcField)

						Do CASE
						Case lvValue = "NULL"
							lvValue = .NULL.
						Case lcType $ "CM"
							*lcValue =
						Case lcType $ "NIFY"
							lvValue = VAL(lvValue)
						Case lcType = "T"
							lnYear = VAL(SUBSTR(lvValue, 1, 4))
							lnMonth = VAL(SUBSTR(lvValue, 6, 2))
							lnDay = VAL(SUBSTR(lvValue, 9, 2))
							If lnYear=0 and lnMonth=0 and lnDay=0
								lvValue = {// ::}
							Else
								lnHours = VAL(SUBSTR(lvValue, 12, 2))
								lnMin = VAL(SUBSTR(lvValue, 15, 2))
								lnSec = VAL(SUBSTR(lvValue, 18, 2))
								lvValue = Datetime(lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec)
							Endif
						Case lcType = "D"
							lnYear = VAL(SUBSTR(lvValue, 1, 4))
							lnMonth = VAL(SUBSTR(lvValue, 6, 2))
							lnDay = VAL(SUBSTR(lvValue, 9, 2))
							If lnYear=0 and lnMonth=0 and lnDay=0
								lvValue = {//}
							Else
								lvValue = DATE(lnYear, lnMonth, lnDay)
							Endif
						Case lcType = "L"
							If THIS.lusefoxtypes
								lvValue = EVAL(lvValue)
							Else
								If lvValue = "True"
									lvValue = .T.
								Else
									lvValue = .F.
								Endif
							Endif
						Case lcType = "G"
							Loop
						Otherwise
							lvValue = EVAL(lvValue)
						Endcase
						Replace (lcField) WITH lvValue
					Endif
				Next
			Next
		Endif
		Return .t.
	EndProc 
	*==============================================================================================

	*==============================================================================================
	Procedure adoxmltocursor
		Lparameter lvXML, lcAlias
		* {jmm} lvXml es string, o bien el nodo Root <xml..> (NO el XMLDOMDocument)
 
		Local loXML, lnF, lnSize, lcCreate, loDocRoot, llRet, loData

		This.lerror = .F.
		This.cerrormsg = ""

		If VARTYPE(lvXML)#"O" AND (VARTYPE(lvXML)#"C" OR EMPTY(lvXML))
			* {jmm} IF NOT INLIST(VARTYPE(lvXML),"O","C") OR EMPTY(lvXML)
			This.cerrormsg = "No XML input passed."
			Return .F.
		Endif

		If EMPTY(lcAlias)
			lcAlias = "__CGenXml"
		Endif

		If VARTYPE(lvXML) # "O"
			loXML = CreateObjectXmlDom()
			loXML.LoadXML( lvXML )
			*** Check for parsing error
			If !EMPTY(loXML.ParseError.reason)
				This.cerrormsg = loXML.ParseError.reason + chr(13)+chr(10) + ;
					"Line: " + TRANSFORM(loXML.ParseError.Line) + chr(13)+chr(10) +;
					loXML.ParseError.SrcText
				Return .F.
			Endif

			*** Make sure spaces are returned properly
			loXML.PreserveWhiteSpace = .T.

			*** get the root element node
			loDocRoot = loXML.DocumentElement
			If ISNULL(loDocRoot)
				This.cerrormsg = "Invalid data root. Data must be in child of document root."
				Return .F.
			Endif
		Else
			loDocRoot = lvXML
		Endif


		If !USED(lcAlias)
			This.buildcursorfromadoxml(loDocRoot.firstChild,lcAlias)
		Else
			Sele (lcAlias)
		Endif

		*** Now append the data from the XML

		*** Get the Data root element
		loData = loDocRoot.SelectNodes("rs:data/z:row")
		If ISNULL(loData)
			This.cerrormsg = "No data provided for element"
			Return .F.
		Endif

		llRet =  THIS.ParseAdoXmlToCursorOld( loData)

		Store null to loXML, loDocRoot, loData

		Return llRet
	Endproc
	*==============================================================================================

	*==============================================================================================
	Procedure xmlvaluetofoxvalue
		Lparameter lcXMLValue, lcXMLtype, lvStore, lcFoxType
		Local  lcType
		Local lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec
 		Local lcXMLDoc, lvResult
 
		If Empty(lcFoxType)
			lcType = THIS.xmltypetofoxtype(lcXMLtype)
		Else
			lcType = lcFoxType
			lcXMLtype = "?"
		Endif

		Do CASE
		Case lcXMLValue = "NULL"
			lcXMLValue = .NULL.
		Case lcType $ "CM"
			*** Do nothing - value is Ok
		Case lcType $ "NIFY"
			lcXMLValue = VAL(lcXMLValue)
		Case lcType = "T"
			lnYear = VAL(SUBSTR(lvValue, 1, 4))
			lnMonth = VAL(SUBSTR(lvValue, 6, 2))
			lnDay = VAL(SUBSTR(lvValue, 9, 2))
			If lnYear=0 and lnMonth=0 and lnDay=0
				lcXMLValue = {// ::}
			Else
				lnHours = VAL(SUBSTR(lvValue, 12, 2))
				lnMin = VAL(SUBSTR(lvValue, 15, 2))
				lnSec = VAL(SUBSTR(lvValue, 18, 2))
				lcXMLValue = Datetime(lnYear, lnMonth, lnDay, lnHours, lnMin, lnSec)
			Endif
		Case lcType = "D"
			lnYear = VAL(SUBSTR(lvValue, 1, 4))
			lnMonth = VAL(SUBSTR(lvValue, 6, 2))
			lnDay = VAL(SUBSTR(lvValue, 9, 2))
			If lnYear=0 and lnMonth=0 and lnDay=0
				lcXMLValue = {//}
			Else
				lcXMLValue =  DATE(lnYear, lnMonth, lnDay)
			Endif
		Case lcType = "L"
			If THIS.lusefoxtypes
				lcXMLValue = EVAL(lcXMLValue)
			Else
				If lcXMLValue = "1" OR lcXMLValue = "True"
					lcXMLValue = .T.
				Else
					lcXMLValue = .F.
				Endif
			Endif
		Case lcType = "G"
			Loop
		Case lcXMLtype = "record" or lcXMLtype="object"
			If VARTYPE(lvStore) = "O"
				*** If we have an object passed as input - try to parse it
				lcXMLDoc = THIS.cxmlheader   + "<xdoc>" + lcXMLValue + "</xdoc>"
				lvResult = THIS.xmltoobject(lcXMLDoc,lvStore)
				Return lvResult
			Endif
			If ISNULL(lvStore)  && Create object on the fly
				*** If we have an object passed as input - try to parse it
				lcXMLDoc = THIS.cxmlheader   +  "<xdoc>" + lcXMLValue + "</xdoc>"
				lvResult = THIS.xmltoobject(lcXMLDoc)
				Return lvResult
			Endif
		Otherwise
			lcXMLValue = EVAL(lcXMLValue)
		Endcase

		Return lcXMLValue

	Endproc
	*==============================================================================================

EndDefine

*************************************************************************
Define Class CReadXml as Custom
	*===================================================================
	* Clase auxiliar: lee y valida un XML, vuelca los nodos especificados
	* a propiedades del mismo objeto; puede anidarse para distintos niveles.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
	* Propiedad ChildList (especificaciones para el parsing),
	* una o varias lineas separadas por CR, de la forma:
	* 		  prop[=clase];<elem_name;options
	*  o bien
	*         prop[=clase];xpath;options
	* Ejemplos:
	*   "tIdCliente;<IdCliente"		prop. tIdCliente (texto), requiere elem. IdCliente
	*   "tIdCliente;<IdCliente;?"	...idem, opcional (no da error si falta)
	*   "tCliente;<IdCliente"		le asigna nombre tCliente a la prop
	*   "xData;<Data"				prop. xData (XML), requiere elem. Data
	*   "xData;*[@name='Data']" 	...idem, pero evalua ese XPath en vez de "Data"
	*   "oParam=RXParam;<Param"  	prop.oPar, instancia e invoca clase RXParam
	*   
	Protected ChildList
	ChildList = ""
	
	*==============================================================================================
	Function Load( loXmlDom as MSXML2.DOMDocument30, lcXml, lcStartXPath)
		* Carga un XML y/o realiza el parse a partir del nodo indicado
		* loXmlDom [opc]: XMLDOM document; si es null lo crea 
		* lcXml [opc]: XML a cargar en el document; si vacio asume ya cargado
		* lcStartXPath [opc]: primer nodo para iniciar parse (ej. "Root"); 
		*  		si vacio asume el documentElement ("*") sin validar su nombre.
		* Retorna string vacio si Ok, o mensaje de error.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcErr, lc
		Local loNode as MSXML2.IXMLDOMNode
		
		lcErr = ""
		*-- verifica / crea document y carga XML
		If Vartype(loXmlDom)#'O'
			loXmlDom = CreateObjectXmlDom()
		EndIf 
		If Empty(lcErr) and not Empty(lcXml)
			loXmlDom.loadXML( lcXml)
			If loXmlDom.parseError.errorCode # 0
				lcErr = loXmlDom.parseError.reason
			EndIf 
		EndIf 
				
		*-- posiciona en el primer nodo a parsear
		If Empty(lcErr)
			lc = Iif(Empty(lcStartXPath),"*",lcStartXPath)
			loNode = loXmlDom.selectSingleNode(lc)
			If IsNull(loNode)
				lcErr = "Falta nodo inicial: "+lc
			EndIf 
		EndIf 
		
		*-- invoca al parsing
		If Empty(lcErr)
			lcErr = This.Parse( loNode, loNode.nodeName)
		EndIf 
		
		*-- retorna
		loNode = null
		loXmlDom = null
		Return lcErr
	EndFunc 
	*==============================================================================================
	
	*==============================================================================================
	Function Parse( loBase as MSXML2.IXMLDOMNode, lcRelPath)
		* Realiza el parsing validando y conservando propiedades especificadas
		* Retorna string vacio si Ok, o mensaje de error.
		* IMPORTANTE: si se especifica XPath, 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnL, lcLine, lcErr, loChild
		Local lcClass, lcOptions, lcXPath, lcProp, ln, lc, llExact, llOk
		Local loNode as MSXML2.IXMLDOMNode
		
		loNode = loBase.firstChild
		loBase.ownerDocument.setProperty("SelectionLanguage","XPath")
		lcErr = ""
		loChild = null

		*-- itera lineas de la especificacion
		For lnL=1 to Memlines(This.ChildList)
			lcLine = Mline(This.ChildList, lnL)
			
			*-- extrae lcProp y lcClass 
			ln = At(';',lcLine)
			If ln>0
				lcProp = Left(lcLine, ln-1)
				lcLine = Substr(lcLine, ln+1)
			Else
				lcErr = "Especificación inválida en "+This.Class 
				Exit
			EndIf 
			ln = At('=',lcProp)
			If ln>0 and Left(lcProp,1)='o' && si es prop. oXXXX y está la clase
				lcClass = Substr(lcProp,ln+1)
				lcProp = Left(lcProp,ln-1)
			Else
				lcClass = ""
			EndIf
			
			*-- extrae lcXPath y lcOptions
			ln = At(';',lcLine)
			If ln>0 && si hay opciones
				lcOptions = Substr(lcLine,ln+1)
				lcXPath = Left(lcLine,ln-1)
			Else
				lcOptions = ""
				lcXPath = lcLine
			EndIf

			*-- verifica el nodo actual
			llExact = Left(lcXPath,1)='<'
			If llExact
				lcXPath = Substr(lcXPath,2)
				llOk = not IsNull(loNode) and loNode.nodeName == lcXPath
			Else
				llOk = not IsNull(loNode) and not IsNull(loNode.selectSingleNode("self::"+lcXPath))
			EndIf 
			If not llOk
				If "?" $ lcOptions   && si es opcional saltea esta linea
					Loop
				Else
					lcErr = "Falta elemento "+lcRelPath+"/"+lcXPath
					Exit
				EndIf 
			EndIf
			
			*-- si corresponde invoca a clase recursivamente
			If not Empty(lcClass)
				loChild = CreateObject(lcClass)
				lcErr = loChild.Parse( loNode, lcRelPath+"/"+lcXPath)
				If not Empty(lcErr)
					Exit
				EndIf 
			EndIf 

			*-- agrega la propiedad
			If not Empty(lcProp)
				This.AddProperty( lcProp,;
						Iif(Left(lcProp,1)='t',loNode.text,;
						Iif(Left(lcProp,1)='o',loChild,;
						Iif(Left(lcProp,1)='x' and not IsNull(loNode.firstChild),;
							loNode.firstChild.xml,Null))))
			EndIf 
			
			*-- avanza al siguiente nodo
			loChild = null
			loNode = loNode.nextSibling
		Next 

		Return lcErr
	EndFunc 
	*==============================================================================================
	
	*==============================================================================================
	Function Release()
		* Para mantener la misma interfaz de las restantes clases; 
		* en la implementación actual no necesita hacer nada acá.
		Return null 
	EndFunc 
	*==============================================================================================
	
EndDefine 

***************************************************************************************************
Function CreateObjectXmlDom
	* Funcion centralizada de creación de DOMDocument XML en las aplicaciones
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
	Return CreateObject("MSXML2.DomDocument.3.0")
EndFunc 
***************************************************************************************************

