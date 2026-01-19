
* _Test_comprobater.Prg
* Programa para test en desarrollo
#DEFINE ES_DESARROLLO   .T.        && .T. usa clases en modo VFP
#DEFINE COM_SERVER "FACBIZ"

CLEAR ALL
CLOSE ALL

SET TALK OFF
SET DELE ON

#IF ES_DESARROLLO
   DO ("..\"+COM_SERVER+"\Progs\SetLibs.Prg")
   goFaccomprobater = CREATEOBJECT("Faccomprobater", COM_SERVER)
#ELSE
   goFaccomprobater = CREATEOBJECT(COM_SERVER+".Faccomprobater")
#ENDIF
CLEAR
*


? "-- ReimpresionComp"
store "" to gcXmlErr
*lnIdTipoCompent,lnIdbent,lnIdFactent,lnNroCompContraMov,lcNroCompReimp
MostrarResult("goFaccomprobater.ReimpresionComp(@gcXmlErr, 'MiTerminal','TS.ATT',5,4884,2,0,0)")
*Ejecutar("gcXmlData=gocontadorlegal.ActualizarNro(@gcXmlErr, 'MiTerminal','TS.ATT', 2, 53,99,'2002-05-18 15:31:17.550')")
wait '(ahora va gcXmlErr...)'
? gcXmlErr

*!*	? "-- CompararMontos"
*!*	store "" to gcXmlErr
*!*	MostrarResult("goFaccomprobater.CompararMontos(@gcXmlErr, 'MiTerminal','TS.ATT',5,4000,2)")
*!*	*Ejecutar("gcXmlData=goFaccomprobater.CompararMontos(@gcXmlErr, 'MiTerminal','TS.ATT', 5, 4000,2)")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? "-- AsignarNumLegal"
*!*	store "" to gcXmlErr
*!*	*lnIdTipoCompent,lnIdbent,lnIdFactent,lnNroCompContraMov,lcNroCompReimp
*!*	MostrarResult("goFaccomprobater.AsignarNumLegal(@gcXmlErr, 'MiTerminal','TS.ATT',5,4000,2,9999,'2002-06-03 15:52:36.203')")
*!*	*Ejecutar("gcXmlData=gocontadorlegal.ActualizarNro(@gcXmlErr, 'MiTerminal','TS.ATT', 2, 53,99,'2002-05-18 15:31:17.550')")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? "-- Libro Iva Ventas"
*!*	store "" to gcXmlErr
*!*	*lnIdTipoCompent,lnIdbent,lnIdFactent,lnNroCompContraMov,lcNroCompReimp
*!*	MostrarResult("goFaccomprobater.GenerarLibroIvaVentas(@gcXmlErr, 'MiTerminal','TS.ATT',{01/01/2002},{08/06/2002})")
*!*	*Ejecutar("gcXmlData=gocontadorlegal.ActualizarNro(@gcXmlErr, 'MiTerminal','TS.ATT', 2, 53,99,'2002-05-18 15:31:17.550')")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

*!*	? "-- Libro Iva Ventas"
*!*	store "" to gcXmlErr
*!*	*lnIdTipoCompent,lnIdbent,lnIdFactent,lnNroCompContraMov,lcNroCompReimp
*!*	MostrarResult("goFaccomprobater.GenerarLibroIvaVentas(@gcXmlErr, 'MiTerminal','TS.ATT',{01/01/2002},{08/06/2002})")
*!*	*Ejecutar("gcXmlData=gocontadorlegal.ActualizarNro(@gcXmlErr, 'MiTerminal','TS.ATT', 2, 53,99,'2002-05-18 15:31:17.550')")
*!*	wait '(ahora va gcXmlErr...)'
*!*	? gcXmlErr

PROC MostrarResult( lcExpr)
   ? lcExpr+"="+STRTRAN(STRTRAN(TRAN(EVAL(lcExpr)),CHR(10),""),CHR(13),CHR(13)+CHR(10))
 *             StrToFile(tran(eval(lcExpr)),"c:\1\temp4.xml")
   RETURN
ENDPROC


PROC Ejecutar( lcCmd)
   ? lcCmd
   &lcCmd
   RETURN
ENDPROC

