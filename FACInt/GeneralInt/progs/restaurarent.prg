* Restaurar entorno de desarrollo despues de cancelacion
* (cuando goApp ya no existe)

LOCAL lnForms, llDone

lnForms = _SCREEN.FORMCOUNT
llDone = .T.

DO WHILE lnForms > 0 AND llDone
	llDone = _SCREEN.FORM(lnForms).QUERYUNLOAD()
	IF llDone
		_SCREEN.FORM(lnForms).RELEASE
		lnForms = lnForms - 1
	ENDIF
ENDDO
DO WHILE lnForms > 0 
	_SCREEN.FORMs(lnForms).RELEASE
	lnForms = lnForms - 1
ENDDO

WITH _SCREEN
	FOR i = 1 TO _SCREEN.CONTROLCOUNT
		_SCREEN.REMOVEOBJECT(_SCREEN.CONTROLS(1).NAME)
	ENDFOR
	.CAPTION = VERSION() + " - AHOLD - SGC3 -"
	.ICON = ""
	.PICTURE = ""
	.BORDERSTYLE = 3
	.CONTROLBOX = .T.
	.MAXBUTTON = .T.
	.MINBUTTON = .T.
	.MOVABLE = .T.
	.LEFT = -4
	IF RIGHT(LEFT(VERSION(1),16),1) = '7' THEN
		.TOP = 38
	ELSE
		.TOP=-4
	ENDIF
ENDWITH
_SCREEN.WINDOWSTATE = 2
SET STATUS BAR ON

If Wexist("Standard")
	SHOW WINDOW Standard
Endif
If Wexist("Estándar")
	SHOW WINDOW Estándar
Endif
IF WEXIST("Visual FoxPro Debugger")
	RELEASE WINDOW "Visual FoxPro Debugger"
ENDIF
IF WEXIST("Project Manager")
	ACTIVATE WINDOW "Project Manager" SAME
ENDIF
SET SYSM TO DEFA
CLOSE DATA ALL
CLEAR CLASS ALL
ON ERROR
CAPSLOCK(.F.)
SET SYSMENU TO DEFAULT
CLOSE DATA ALL
CLEAR CLASS ALL
CLEAR EVENTS
DOEVENTS
ON SHUTDOWN
