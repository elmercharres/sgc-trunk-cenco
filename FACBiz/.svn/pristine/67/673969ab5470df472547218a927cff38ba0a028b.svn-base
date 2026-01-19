* _Test_Procesos.Prg
* Programa para test en desarrollo

#DEFINE ES_DESARROLLO   .T.        && .T. usa clases en modo VFP
#DEFINE COM_SERVER "INGBiz"

clear all 
close all
set talk off
set dele on
*Set Printer on 
*Set Printer to file error.txt

#IF ES_DESARROLLO
	do ("..\"+COM_SERVER+"\Progs\SetLibs.Prg")
	goProceso = createobject("ComprobaTer", COM_SERVER)
#ELSE
	goProceso = createobject(COM_SERVER+"ComprobaTer")
#ENDIF
*	Function reimpresioncomp(lcxmlerr,lcterminal,lcreqformats,lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
clear

*!*	? 
*!*	? "-- Cobrados"
*!*	store "" to gcXmlErr
*!*	MostrarResult("goProceso.Cobrados(@gcXmlErr, 'MiTerminal', 'TS.ATT' )")

*!*	If Not Empty(gcXmlErr)
*!*		wait '(ahora va gcXmlErr...)'
*!*		? gcXmlErr
*!*	EndIf

*!*	*FECHA=Ctod("01/02/2002")
*!*	? "-- Control de Saldos"
*!*	clear
*!*	store "" to gcXmlErr
*!*	MostrarResult("goProceso.ControlSaldos(@gcXmlErr, 'MiTerminal', 'TS.ATT','31/05/2000',222,1)")

? "-- Reimpresion de comp"
clear
	store "" to gcXmlErr
	MostrarResult("goProceso.reimpresioncomp(@gcXmlErr, 'MiTerminal', 'TS.ATT',5,4002,520,0,0))")
*(lcxmlerr,lcterminal,lcreqformats,lnidtipocompent,lnidbent,lnidfactent,lnnrocompcontramov,lcnrocompreimp)
If Not Empty(gcXmlErr)
	wait '(ahora va gcXmlErr...)'
	? gcXmlErr
EndIf

*!*	? 
*!*	? "-- Lee"
*!*	store "" to gcXmlErr, gcXmlData
*!*	Ejecutar("gcXmlData=goTipoVale.Leer(@gcXmlErr, 'MiTerminal', 'DS.ADO', 2)")
*!*	? gcXmlData
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? 
*!*	? "-- Modifica y regraba"
*!*	Ejecutar("gcXmlData=strtran(gcXmlData,[Descrip='],[Descrip='!])")
*!*	MostrarResult("goTipoVale.Modificar(@gcXmlErr, 'MiTerminal', 'TS.ATT',gcXmlData)")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? 
*!*	? "-- Inserta"
*!*	Ejecutar("gcXmlData=strtran(gcXmlData,[ICQ],[Otro])")
*!*			StrToFile(gcXmlData,"temp\temp.xml")
*!*	MostrarResult("goTipoVale.Insertar(@gcXmlErr, 'MiTerminal', 'TS.ATT',gcXmlData)")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? 
*!*	? "-- Elimina"
*!*	MostrarResult("goTipoVale.Eliminar(@gcXmlErr, 'MiTerminal', 'TS.ATT',8)")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr


*!*	return

Proc MostrarResult( lcExpr)
	? lcExpr+"="+Strtran(Strtran(tran(eval(lcExpr)),Chr(10),""),Chr(13),Chr(13)+Chr(10))
*	StrToFile(tran(eval(lcExpr)),"temp\temp.xml")
	? 'Fin del Test'
	return
endproc

Proc Ejecutar( lcCmd)
	? lcCmd
	&lcCmd
	? 'Fin del Test'
	return
endproc
	
