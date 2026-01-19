* CBiz.Prg
* Clase base para las clases de la capa de negocios, ya sean entidades
* o clases de servicios (ej. CCmd)
* Incluye una referencia al objeto Global de la capa de negocios

**************************************************************************************
Define Class CBiz as CBase
	**********************************************************************************

	Protected Global
	Global = NULL  && referencia privada a objeto global
	
	*==============================================================
	Proc Init( loGlobal, lcCaller)
		* Recibe referencia a loGlobal ya creado, la asigna y ajusta config.
		* del objeto Err segun lo especificado en Global
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- invoca a procesamiento default
		If not DoDefault()
			Return .f.
		EndIf 
		
		*-- asigna ref. a objeto global ya creado
		This.Global = loGlobal
		
		*-- habilita logging de errores en su objeto error
		If not Empty(This.Global.LogErrFile)
			This.Err.SetLogErr( This.Global.LogErrFile)
		EndIf 
		
		*-- habilita logging de instancias en su clase base
		If not Empty(This.Global.LogObjFile)
			If (Empty(lcCaller))
				lcCaller = Program(Program(-1)-1)
			EndIf 
			This.SetLogObj( This.Global.LogObjFile, This.Global.LogObjApp, lcCaller)
		EndIf 
		
		Return .t.
	Endproc

	*==============================================================
	Protected Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Global = Null  && no lo creó => no le invoca Release
		DoDefault()
	Endproc

EndDefine
**************************************************************************************
