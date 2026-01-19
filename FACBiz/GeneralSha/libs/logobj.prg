* LogObj.Prg
* Realiza el logging de creacion o destruccion de cada objeto
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
lparameters tcFile ,;
	tcID, ;
	tcOper, ;
	tcApp, ;
	tcClass, ;
	tcInfo, ;  
	tnSec
	
local lc, lnDurac, lnH, lcDiaJul
	
* Open or create the log file.
If not file(tcFile)
	lc = JustPath(tcFile)
	If not Directory(lc)
		Md (lc)
	EndIf
	lnH = Fcreate(tcFile)
*!*		create table (tcFile) free (ID C(10), TIME C(11), CLASS C(40), ;
*!*			InstFrom C(128), SecInit I, SecLife I)
Else
	lnH = fopen(tcFile,12) && write only, unbuffered
EndIf 

* Log the init/release/destroy operation
If lnH >= 0 Then
	lcDiaJul = Str(Val(Sys(1))-2451545,7) && Dias desde el 1/1/2000
	If tcOper = "Init" 
		tcInfo = Lower(tcInfo)
		lnDurac = -1
	Else && release or destroy
		lnDurac = Int(Seconds())-tnSec
		If lnDurac < 0
			lnDurac = lnDurac+86400
		EndIf 
	EndIf 
	tnSec = Int(Seconds())
	
	lc = tcID+","+lcDiaJul+","+Time()+","+Str(lnDurac,7);
		+","+tcOper+","+tcApp+","+Lower(tcClass)+","+tcInfo+Chr(13)+Chr(10)
	Fseek(lnH,0,2)
	Fwrite(lnH,lc)
	Fclose(lnH)
EndIf 

Return tnSec
