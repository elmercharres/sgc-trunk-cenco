* _Test_Acceso.Prg
* Programa para test en desarrollo

#DEFINE ES_DESARROLLO   .T.        && .T. usa clases en modo VFP
#DEFINE COM_SERVER "FACBiz"        && Especificar que módulo estoy utilizando
*!*	#DEFINE BIZ "SAPCompEnvioCAB"     && Especificar que clase wrapper se quiere instanciar
*!*	#DEFINE BIZ "ProcAutom"     && Especificar que clase wrapper se quiere instanciar
#DEFINE BIZ "SAPCtaCteCli"
*!* #DEFINE BIZ "FACComprobaTerArti"


*****************
* NO TOCAR
clear all 
close all
set talk off
set dele on
*****************

*****************
* NO TOCAR
#IF ES_DESARROLLO
      do ("..\"+COM_SERVER+"\Progs\SetLibs.Prg")
      goBiz = CreateObject(BIZ)
#ELSE
      goBiz = createobject(COM_SERVER+"."+BIZ)
#ENDIF
goBiz.Init(COM_SERVER)
*****************

Clear

* -- Con estas declaraciones evito el error de gcxmlerr
* Store "" to gcxmlerr
Public gcxmlerr
*!*	SET STEP ON

* -- Luego del gobiz especificar que método se quiere probar.
* -- Los primeros tres parámetros no se tocan (a no ser que reciba un xml DS.ADO)
* -- A partir del cuarto parámetros son los que recibe el método para buscar/filtrar

*!*	MostrarResult("gobiz.CompsClienteNoDevueltos(@gcXmlErr, 'MiTerminal', 'DS.ADO')")
*!*	MostrarResult("gobiz.ProcesarDebitoDevDecom(@gcXmlErr, 'MiTerminal', 'DS.ADO', '0201ARGG')")
*!* MostrarResult("gobiz.GenerarTxtCompsProvEnviados(@gcXmlErr, 'MiTerminal', 'DS.ADO')")

*!* Inserta nueva sugerencia
*!*	MostrarResult("gobiz.ProcesarEnvioSolicitudArti(@gcXmlErr, 'MiTerminal', 'DS.ADO','0201ARGE')")
*!*	lcPath = "C:\Users\eb4716\Desktop\MagicMike\Proyecto Factura para Exportación\NuevaSugerencia3.xml"
*!*	lcXmlBTS = FileToStr(ALLTRIM(lcPath))
*!*	MostrarResult("gobiz.InsertarFactExportacion(@gcXmlErr, 'MiTerminal', 'DS.ADO',lcXmlBTS,'ARG','E',3771151,1,'N')")
&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
*!* MostrarResult("gobiz.PublicarSIDOM(@gcXmlErr, 'MiTerminal', 'TS.ATT',5,327,165,'N')")

&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
SET STEP ON 

**Modifica una sugerencia
*!*lcPath = "C:\Users\eb4716\Desktop\MagicMike\Proyecto Factura para Exportación\xml modificacion 10-09-2021 (3).xml"
*!*	lcPath= "C:\Users\eb4716\Desktop\MagicMike\Requerimientos\Trello 1961 - FAC - Validar cant ingresadas\xml - 1art validos y 1art invalido idfact=148.xml"
*!*	lcXmlBTS = FileToStr(ALLTRIM(lcPath))
*!*	MostrarResult("gobiz.ModificarFactTercExport(@gcXmlErr, 'MiTerminal', 'TS.ATT',lcXmlBTS)")

MostrarResult("gobiz.procesarclie(@gcXmlErr, 'MiTerminal', 'DS.ADO','')")

*****************
* NO TOCAR
Proc MostrarResult( lcExpr)
      Local lcResult
      lcResult = Evaluate(lcExpr)
      MessageBox(lcResult)
      return
EndProc
*****************
*****************
* NO TOCAR
Proc Ejecutar( lcCmd)
      ? lcCmd
      &lcCmd
      return
EndProc

