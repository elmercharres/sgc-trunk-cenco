* CBase.Prg
* CBase - Clase base para todas las clases no visuales (excepto Err)
* CSession - Análoga pero en sesion de datos privada

**************************************************************************************
Define Class CBase as Line
	**********************************************************************************

	Err = NULL   && referencia a objeto propio de info error

	Protected WasReleased
	WasReleased = .f.		&& marca de Release ya realizado
	Protected LogObjPath, LogObjId, LogObjComp, LogObjSec
	LogObjPath = "" 	&& si logging de objetos habilitado, el path completo del arch 
	LogObjId = ""  		&& si logging de objetos habilitado, un id. unico
	LogObjComp = ""      && si logging de objetos habilitado, clase/metodo del COM invocado
	LogObjSec = 0      && si logging de objetos habilitado, segundo de inicio
	
	*==============================================================
	Proc Init()
		* Inicializa el objeto. 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If IsNull(This.Err) && si no lo instanció antes una subclase
			This.Err = CREATEOBJECT("Err", This.Class)  && especifica la clase por si es OLEPUBLIC
		EndIf 
		Return .t.
	Endproc

	*==============================================================
	Procedure SetLogObj( lcLogObjPath, lcLogObjComp, lcCaller)
		* Habilita el logging de objetos 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.LogObjPath = lcLogObjPath
		This.LogObjComp = lcLogObjComp
		This.LogObjId = Sys(2015)
		* [JMarcenaro/Sgc4] se reemplaza esto
		* This.LogObjSec = LogObj( This.LogObjPath, This.LogObjId, "Init", This.LogObjComp, ;
		*			This.Class, lcCaller, -1)
		* por esto:
		If (Vartype(lcCaller) == 'L')
			lcCaller = "?"
		EndIf 
		This.LogObjSec = LogObj( This.LogObjPath, This.LogObjId, "Init", This.LogObjComp, This.Class, lcCaller, -1)
		* hasta acá
	Endproc

	*==============================================================
	Procedure InitLogObj( lcLogObjPath)
		* Inicia (una sola vez en cada ejecucion) el logging de objetos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		
		lc = JustPath(lcLogObjPath)
		If not Directory(lc)
			Md (lc)
		EndIf
		Delete File (lcLogObjPath)
	Endproc

	*==============================================================
	Proc Release( )
		* Fuerza liberación del objeto; previamente invoca código de Cleanup
		* (liberar sus objetos miembros y referencias a otros objetos)
		* Ver Doug Hennig http://msdn.microsoft.com/library/periodic/period99/ft99j8.htm
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.WasReleased
		  Return Null
		EndIf 
		This.Cleanup
		* NO se hace "Release  This" (causa aborto en COM objects)
		* sino que se asigna el retorno (Null) en la misma variable / propiedad 
		* o se utiliza .RemoveObject() si es un objeto contenido
		Return Null
	Endproc

	*==============================================================
	Protected Proc Cleanup( )
		* Invoca (si corresponde) el método para que se liberen sus objetos miembros 
		* No es necesario hacer override de este método, poner en vez el código
		* propio en el método ReleaseMembers() 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.WasReleased
			Return Null
		EndIf 
		This.WasReleased = .T.
		This.ReleaseMembers
	Endproc

	*==============================================================
	Protected Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		If not Empty(This.LogObjPath)
			This.LogObjSec = LogObj( This.LogObjPath, This.LogObjId, "Rele", This.LogObjComp, This.Class, ;
				Iif(Vartype(This.Err)='O',Iif(This.Err.Value==0,"Ok","Err!"),"??"), This.LogObjSec)
		EndIf 
		This.Err = Null  && caso particular Err: por definicion no tiene Release
	Endproc

	*==============================================================
	Proc Destroy( )
		* En la destruccion del objeto fuerza invocacion a Cleanup por si
		* no ocurrió previamente
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Cleanup

		If not Empty(This.LogObjPath)
			LogObj( This.LogObjPath, This.LogObjId, "Dest", This.LogObjComp, This.Class, ;
				"x", This.LogObjSec)
		EndIf 
	Endproc

EndDefine
**************************************************************************************

**************************************************************************************
Define Class CSession as Session
	**********************************************************************************

	Err = NULL   && referencia a objeto propio de info error

	Protected WasReleased
	WasReleased = .f.		&& marca de Release ya realizado
	Protected LogObjPath, LogObjId, LogObjComp, LogObjSec
	LogObjPath = "" 	&& si logging de objetos habilitado, el path completo del arch 
	LogObjId = ""  		&& si logging de objetos habilitado, un id. unico
	LogObjComp = ""      && si logging de objetos habilitado, clase/metodo del COM invocado
	LogObjSec = 0      && si logging de objetos habilitado, segundo de inicio
	
	*==============================================================
	Proc Init()
		* Inicializa el objeto. 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If IsNull(This.Err) && si no lo instanció antes una subclase
			This.Err = CREATEOBJECT("Err", This.Class)  && especifica la clase por si es OLEPUBLIC
		EndIf 
		Return .t.
	Endproc

	*==============================================================
	Procedure SetLogObj( lcLogObjPath, lcLogObjComp, lcCaller)
		* Habilita el logging de objetos 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.LogObjPath = lcLogObjPath
		This.LogObjComp = lcLogObjComp
		This.LogObjId = Sys(2015)
		This.LogObjSec = LogObj( This.LogObjPath, This.LogObjId, "Init", This.LogObjComp, ;
			This.Class, lcCaller, -1)
	Endproc

	*==============================================================
	Procedure InitLogObj( lcLogObjPath)
		* Inicia (una sola vez en cada ejecucion) el logging de objetos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lc
		
		lc = JustPath(lcLogObjPath)
		If not Directory(lc)
			Md (lc)
		EndIf
		Delete File (lcLogObjPath)
	Endproc

	*==============================================================
	Proc Release( )
		* Fuerza liberación del objeto; previamente invoca código de Cleanup
		* (liberar sus objetos miembros y referencias a otros objetos)
		* Ver Doug Hennig http://msdn.microsoft.com/library/periodic/period99/ft99j8.htm
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.WasReleased
		  Return Null
		EndIf 
		This.Cleanup
		* NO se hace "Release  This" (causa aborto en COM objects)
		* sino que se asigna el retorno (Null) en la misma variable / propiedad 
		* o se utiliza .RemoveObject() si es un objeto contenido
		Return Null
	Endproc

	*==============================================================
	Protected Proc Cleanup( )
		* Invoca (si corresponde) el método para que se liberen sus objetos miembros 
		* No es necesario hacer override de este método, poner en vez el código
		* propio en el método ReleaseMembers() 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.WasReleased
			Return Null
		EndIf 
		This.WasReleased = .T.
		This.ReleaseMembers
	Endproc

	*==============================================================
	Protected Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		If not Empty(This.LogObjPath)
			This.LogObjSec = LogObj( This.LogObjPath, This.LogObjId, "Rele", This.LogObjComp, This.Class, ;
				Iif(Vartype(This.Err)='O',Iif(This.Err.Value==0,"Ok","Err!"),"??"), This.LogObjSec)
		EndIf 
		This.Err = Null  && caso particular Err: por definicion no tiene Release
	Endproc

	*==============================================================
	Proc Destroy( )
		* En la destruccion del objeto fuerza invocacion a Cleanup por si
		* no ocurrió previamente
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Cleanup

		If not Empty(This.LogObjPath)
			LogObj( This.LogObjPath, This.LogObjId, "Dest", This.LogObjComp, This.Class, ;
				"x", This.LogObjSec)
		EndIf 
	Endproc

EndDefine
**************************************************************************************


*==============================================================
Procedure _Cbase_PrepSession( llIncluirSetsGlobales)
	* Prepara sets de una nueva sesion de datos 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

	Set TALK off   && esto antes que nada
	Set CENTURY ON
	Set CONFIRM OFF
	Set CPDIALOG OFF
	Set DELETED ON
	Set DATE TO DMY
	Set DELIMITERS OFF
	Set ESCAPE OFF
	Set EXACT OFF
	Set EXCLUSIVE OFF
	Set FIXED OFF
	Set HOURS TO 24
	Set MEMOWIDTH TO 80
	Set MULTILOCKS ON
	Set NOTIFY OFF
	Set REPROCESS TO 0
	Set SAFETY OFF
	Set SEPARATOR TO ","
	Set STRICTDATE TO 0
	Set POINT TO "."
	Set DECIMALS TO  2
	
	* Proyecto Estabilizacion de SGC Etapa II
	* Se configura la "Foreground Memory" de Fox a 300MB
	Sys(3050, 1, 314572800)
	
	If llIncluirSetsGlobales
		Set Clock Status
		Set Scoreboard Off
		Set Status Off
		Set Status Bar Off	
	EndIf 
#If Version(5) >= 800
	Set enginebehavior 70  && para compatibilidad de sentencias SELECT - SQL
#Endif
	Return
	
	
**************************************************************************************
