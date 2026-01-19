* CCrono
* Clase para Cronómetro (logging de eventos y tiempo)
*
* OJO! Código compartido entre componentes Biz y aplicaciones de interfaz!

#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralSha\Libs\Ado.h"

*************************************************************************
Define Class CCrono as CBase
	*===================================================================
	
	Proceso = ""   && ej. "Pxy.Invocar"
	Ident = ""     && ej. "Cliente.LeerCompleto"
	
	Protected NroSec,SegIni,SegUlt,Alias,Activo,LogFile
	NroSec = 0
	SegIni = 0
	SegUlt = 0
	Alias = ""
	Activo = .f.
	LogFile = ""
	
	*===================================================================
	Function Init( loGlobal, lcLogFile, lcProceso, lcIdent)
		* loGlobal puede utilizarse durante el método Init
		* pero no se guarda para evitar referencias circulares
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ln
		
		If not DoDefault()
			Return .f.
		EndIf 
		*-- prepara
		This.Proceso = lcProceso
		This.LogFile = lcLogFile
		This.Alias = JustStem(This.LogFile)
		This.Ident = Iif(Empty(lcIdent),'',lcIdent)
		If not Used(This.Alias)
			If File(This.LogFile)
				USE (This.LogFile) Alias (This.Alias) In 0
			Else
				ln = Select(1)
				Create Table (This.LogFile) free (Proceso C(30),Ident C(40),Seg Y,SegAcum Y,Paso C(40),FHora T)
				USE (This.LogFile) In (This.Alias) Shared
			EndIf 
		EndIf 

		*-- habilita logging de instancias en su clase base
		If Vartype(loGlobal)='O' and not Empty(loGlobal.LogObjFile)
			This.SetLogObj( loGlobal.LogObjFile, loGlobal.LogObjApp, Program(Program(-1)-1))
		EndIf 
	Endfunc

	*===================================================================
	Function Iniciar()
		* Iniciar registro para este objeto
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnSeg

		lnSeg = seconds()
		This.NroSec = 0
		This.SegIni = lnSeg
		This.SegUlt = lnSeg
		This.GrabarLog( lnSeg, "Inicia")
		This.Activo = .t.
	Endfunc

	*===================================================================
	Function Registrar( lcPaso)
		* Registrar un paso intermedio para este objeto
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		This.GrabarLog( seconds(), lcPaso)
	Endfunc

	*===================================================================
	Function Terminar()
		* Terminar registro para este objeto
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.NroSec = 9999
		This.GrabarLog( seconds(), "Termina")
		This.Activo = .f.
	Endfunc

	*===================================================================
	Function Abortar()
		* Fin anormal del registro para este objeto (destruccion sin Terminar)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.GrabarLog( seconds(), "Aborta")
		This.Activo = .f.
	Endfunc

	*===================================================================
	Protected Function GrabarLog( lnSeg, lcPaso)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Insert into (This.Alias) (Proceso,Ident,Paso,FHora,Seg,SegAcum);
				values (This.Proceso,This.Ident, Transform(This.NroSec,"@L ####.")+lcPaso,;
				Datetime(), lnSeg-This.SegUlt, lnSeg-This.SegIni)
		This.NroSec = This.NroSec+1
		This.SegUlt = lnSeg
	Endfunc

	*===================================================================
	Function Destroy()
		* Fin anormal sin pasar previamente por "Terminar"
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.Activo
			This.Abortar()
		EndIf 
		DoDefault()
	Endfunc

	*==============================================================
	Proc ReleaseMembers( )
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*      y asignar el retorno (null) a la propiedad correspondiente
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Used( This.Alias)
			use in ( This.Alias)
		EndIf 
		DoDefault()
	Endproc

Enddefine


*************************************************************************
