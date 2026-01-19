* Programa generado automaticamente por FlexVfp en el Update del proyecto.
* Fecha y hora de generación: 11/ene/2021 13:26
* No modificarlo manualmente y NO INCLUIRLO en Source Control
*
* En proyectos de front-end retorna el id y nombre de la aplic. master

lparameters llNoShared

Set Classlib To ;
	libs\cfacturacion.vcx,;
	libs\aplicacion.vcx,;
	libs\cpagosfact.vcx,;
	libs\cpagosfacturacion.vcx,;
	libs\utilssgl.vcx,;
	libs\cpagos.vcx,;
	generalint\libs\caplicacion.vcx,;
	generalint\libs\cforms.vcx,;
	generalint\libs\cnativas.vcx,;
	generalint\libs\utils.vcx,;
	generalint\libs\tlist.vcx,;
	generalint\libs\creports.vcx,;
	generalint\libs\ctreeview.vcx,;
	generalint\libs\organiza.vcx,;
	generalint\libs\coptionsrpt.vcx,;
	generalint\libs\conectados.vcx,;
	generalint\libs\cseleccion.vcx,;
	generalint\libs\cmdbase.vcx,;
	generalint\libs\_controlcambioprecios.vcx,;
	generalint\libs\wwipstuff.vcx,;
	generalint\libs\aplicacionlog.vcx additive

Set Procedure To ;
	libs\res.prg,;
	progs\main.prg,;
	progs\validaciones.prg,;
	libs\filtrarempresas.prg,;
	generalint\libs\cpxy.prg,;
	generalint\libs\cpxymgr.prg,;
	generalint\libs\cpxyweb.prg,;
	generalint\libs\cmail.prg,;
	generalint\progs\clibgral.prg,;
	generalint\progs\cmain.prg,;
	generalint\progs\errores.prg,;
	generalint\progs\salir.prg,;
	generalint\progs\ide.prg,;
	generalint\libs\intl.prg,;
	generalint\libs\wwcollections.prg,;
	generalint\libs\wwconfig.prg,;
	generalint\libs\wweval.prg,;
	generalint\libs\wwhttpheader.prg,;
	generalint\libs\wwlocaleinfo.prg additive

If Not llNoShared

	Set Procedure To ;
		generalsha\libs\cbase.prg,;
		generalsha\libs\ccrono.prg,;
		generalsha\libs\cgenxml.prg,;
		generalsha\libs\cres.prg,;
		generalsha\libs\logobj.prg,;
		generalsha\libs\err.prg,;
		generalsha\libs\wwapi.prg,;
		generalsha\libs\wwutils.prg,;
		generalsha\libs\wwhttp.prg,;
		generalsha\libs\wwsoap.prg,;
		generalsha\libs\wwxml.prg,;
		generalsha\libs\cstringbuilder.prg additive
EndIf

return 'FAC'+Chr(13)+'FACBiz'
