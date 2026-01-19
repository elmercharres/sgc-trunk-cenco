*------------------------------------------------------------------------
*  LibGral - Biblioteca de funciones de uso general
*------------------------------------------------------------------------

*------------------------------------------------------------------------
FUNCTION _Pregunta( tcTexto, tcDefault, tlCancelar)
*------------------------------------------------------------------------
*  _Pregunta - Formula una pregunta, retorna .t. / .f.
*  Param.: texto y [opc] valor default ('S' o 'N')
*  Si se especifica tlCancelar permite cancelar (retorna .NULL)
*------------------------------------------------------------------------
	LOCAL lnRet
	IF TYPE("goPresentador") = "O"
		lnRet = goPresentador.Mensaje( STRTRAN(tcTexto,"|",CHR(13)), ;
			32+IIF(TYPE('tcDefault')='C' AND tcDefault$'Nn', 256, 0);
			+IIF(tlCancelar,3,4),'Pregunta')
	ELSE
		lnRet = MESSAGEBOX( STRTRAN(tcTexto,"|",CHR(13)), ;
			32+IIF(TYPE('tcDefault')='C' AND tcDefault$'Nn', 256, 0);
			+IIF(tlCancelar,3,4),'Pregunta')
	ENDIF

	IF lnRet = 2  && cancelar
		RETURN .NULL.
	ENDIF
	RETURN lnRet = 6

ENDFUNC

*------------------------------------------------------------------------
PROCEDURE _Error( tcTexto)
*------------------------------------------------------------------------
*  _Error - Muestra un cartel de error (!!!)
*------------------------------------------------------------------------
	IF TYPE("goPresentador") = "O"
		= goPresentador.Mensaje( STRTRAN(tcTexto,"|",CHR(13)), 16,'Error')
	ELSE
		= MESSAGEBOX( STRTRAN(tcTexto,"|",CHR(13)), 16,'Error')
	ENDIF

ENDPROC

*------------------------------------------------------------------------
PROCEDURE _Warning( tcTexto)
*------------------------------------------------------------------------
*  _Warning - Muestra un mensaje de advertencia (!)
*------------------------------------------------------------------------
	IF TYPE("goPresentador") = "O"
		= goPresentador.Mensaje( STRTRAN(tcTexto,"|",CHR(13)), 48,'Advertencia')
	ELSE
		= MESSAGEBOX( STRTRAN(tcTexto,"|",CHR(13)), 48,'Advertencia')
	ENDIF

ENDPROC

*------------------------------------------------------------------------
PROCEDURE _Mensaje( tcTexto)
*------------------------------------------------------------------------
*  _Mensaje - Muestra un mensaje informativo (i)
*------------------------------------------------------------------------
	IF TYPE("goPresentador") = "O"
		= goPresentador.Mensaje( STRTRAN(tcTexto,"|",CHR(13)), 64,'Mensaje')
	ELSE
		= MESSAGEBOX( STRTRAN(tcTexto,"|",CHR(13)), 64,'Mensaje')
	ENDIF
	
ENDPROC

*------------------------------------------------------------------------
PROCEDURE _Notificar( tcCodMsg)
*------------------------------------------------------------------------
*  _Notificar - Muestra una advertencia o mensaje informativo (o nada)
*               analizando un string cod/msg.
*               Retorna el mismo parametro recibido.
*------------------------------------------------------------------------
	IF LEN(tcCodMsg) > 1 && si hay algun mensaje a notificar

		IF ASC( tcCodMsg) # 0 && si hubo error (advertencia)
			_Warning( SUBS(tcCodMsg,2))
		ELSE               && si no hubo error (mensaje informativo)
			_Mensaje( SUBS(tcCodMsg,2))
		ENDIF

	ENDIF
	RETURN tcCodMsg
ENDPROC


*************************************************
*FUNCTION GetSpecialFolder
* [JMarcenaro/Sgc4] - se agrega esta función
******************
* #DEFINE CSIDL_PROGRAM_FILES 0x0026
* 
PROCEDURE GetSpecialFolder( pnFolderId)

LOCAL cSpecialFolderPath, lc
cSpecialFolderPath = space(255)

DECLARE SHGetSpecialFolderPath IN SHELL32.DLL ;
LONG hwndOwner, ;
STRING @cSpecialFolderPath, ;
LONG nWhichFolder

SHGetSpecialFolderPath(0, @cSpecialFolderPath, pnFolderId)
lc = Alltrim(cSpecialFolderPath)
lc = SubStr(lc,1, Len(lc)-1)
Return lc

ENDPROC

*=========================================================================
DEFINE CLASS CErrorTrap as Custom
* Clase para ejecutar una linea de comando interceptando errores
* Uso:  loTrap = create("CErrorTrap")
*		if loTrap.Do("USE MITABLA") # 0
*          CREATE TABLE .. etc
*       endif	
* o bien:
*       loTrap.Do(...)
*       if loTrap.nError # 0
*			_Warning(loTrap.cMessage)
*--------------------------------------------------------------------------
	nError = 0
	cMessage = ""
	
	PROC Do( lcCmd)
		This.nError = 0
		&lcCmd
		return This.nError
	ENDPROC
	
	PROC Error( lnError, lcMethod, lnLine)
		This.nError = lnError
		This.cMessage = MESSAGE()
	ENDPROC
ENDDEFINE
*=========================================================================
*--- Fin del archivo
