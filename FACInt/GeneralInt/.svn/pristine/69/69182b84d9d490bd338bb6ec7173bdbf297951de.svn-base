Lparameters DeDonde

#Include "GeneralInt\Libs\Strings.h"

If Parameters()=0 && viene por el On ShutDown
	If Type('goApp') == 'O' And Not IsNull(goApp) Then
		loAcc = Createobject("formlogacc", "O")
		loAcc = Null
	EndIf
	Quit
Else
	doevents
	If goApp.EsPcDesarrollo or ;
			gopresentador.mensaje(EXITSYSTEM,MB_YESNO + MB_ICONQUESTION+MB_def2,SALIDA)=6
		DOEVENTS
		Clear events  && sale del Read Events y continua en CMain
	EndIf 
Endif

