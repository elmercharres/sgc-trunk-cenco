* CTrad.Prg
* Clases para objetos Trad (traductores)
*
* OJO! Código compartido entre componentes Biz y aplicaciones de interfaz!

#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralSha\Libs\Ado.h"

*************************************************************************
Define Class CTrad as CBase
	*===================================================================
	
	CodIdioma = "En"
	
	*===================================================================
	Function Init( lcName, loGlobal)
		* loGlobal puede utilizarse durante el método Init
		* pero no se guarda para evitar referencias circulares
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If not DoDefault()
			Return .f.
		EndIf 
		This.Name = lcName

		*-- habilita logging de instancias en su clase base
		If Vartype(loGlobal)='O' and not Empty(loGlobal.LogObjFile)
			This.SetLogObj( loGlobal.LogObjFile)
		EndIf 
	Endfunc

	*===================================================================
	Function Traducir( lcTexto )
		* Retorna el texto traducido
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return lcTexto
	Endfunc

EndDefine

*************************************************************************
Define Class CTradInt as CTrad
	* Implementación para componentes de interfaz
	* (datos guardados en DBFs)
	*************************************************************************

	Protected TablePath
	TablePath = ""
	
	*===================================================================
	Function Init( lcName, loGlobal, lcTablePath)
		* loGlobal puede utilizarse durante el método Init
		* pero no se guarda para evitar referencias circulares
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.TablePath = lcTablePath
		Return DoDefault( lcName, loGlobal)
	EndFunc
	
	*===================================================================
	Function Traducir( lcTexto )
		* Retorna el texto traducido
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
If not Directory("Trad")
  Return lcTexto
EndIf 
		If not Used( This.Name)
			Use (This.TablePath+This.CodIdioma) AGAIN IN 0 Alias (This.Name) noupda
		EndIf 
		Return Iif(Seek(Padr(Upper(lcTexto),120), This.Name, "COrig"),;
			Evaluate(This.Name+".CTrad"), lcTexto+'(*)')
	Endfunc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Used( This.Name)
			use in ( This.Name)
		EndIf 
		DoDefault()
	Endproc

Enddefine

*************************************************************************
Define Class CTradBiz as CTrad
	* Implementación para componentes Biz
	* (datos en SQL Server / Oracle)
	*************************************************************************
	Protected Cmd
	Cmd = Null
	Protected Table, Database
	Table = ""
	Database = ""
	
	*===================================================================
	Function Init( lcName, loGlobal, lcDatabase, lcTable)
		* loGlobal puede utilizarse durante el método Init
		* pero no se guarda para evitar referencias circulares
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Database = lcDatabase
		This.Table = lcTable
		This.Cmd = loGlobal.GetCmd('LNG', 'LNGTrad_')
		Return DoDefault( lcName, loGlobal)
	EndFunc
	
	*===================================================================
	Function Traducir( lcTexto )
		* Retorna el texto traducido
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs
		
If not Directory("Trad")
  Return lcTexto
EndIf 
		
		With This.Cmd
			If Not .IsPrepared()
				If not .Prepare( "Traducir")
					Error "Sin acceso a datos traducción (SQL)"
				EndIf 
			EndIf 
			.AdoCmd.Parameters( 1) = 0   && reset del error
			.AdoCmd.Parameters( beCantParSpUniv+1) = This.Table
			.AdoCmd.Parameters( beCantParSpUniv+2) = Upper(lcTexto)
			loRs = .GetRsAdo()
			If Not .IsOk
				Error .Err.Msg
			EndIf 
			lcRet = Iif(loRs.EOF, lcTexto, loRs.Fields(0).Value)
			loRs.Close
			loRs = Null
		EndWith

		Return lcRet
	Endfunc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not IsNull(This.Cmd)
			This.Cmd.Release   && lo creó ==> lo destruye
		EndIf 
		DoDefault()
	Endproc

Enddefine

*************************************************************************
