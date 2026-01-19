* Programa generado automaticamente por FlexVfp en el Update del proyecto.
* Fecha y hora de generación: 19/ene/2022 10:09
* No modificarlo manualmente y NO INCLUIRLO en Source Control
*
* En proyectos de front-end retorna el id y nombre de la aplic. master

lparameters llNoShared

Set Procedure To ;
	libs\globalsvr.prg,;
	libs\biztipomovimiento.prg,;
	libs\bizctacte.prg,;
	libs\bizctactecancel.prg,;
	libs\bizctactereemp.prg,;
	libs\cbizent_fac.prg,;
	libs\biztipocompinterno.prg,;
	libs\biztipocompprov.prg,;
	libs\biztipodocinterno.prg,;
	libs\bizdocpf.prg,;
	libs\bizfacparte.prg,;
	libs\bizfacpf.prg,;
	libs\bizfacpfarti.prg,;
	libs\bizfacpfpr.prg,;
	libs\bizfacpftotal.prg,;
	libs\bizfacprov.prg,;
	libs\bizfacprovc.prg,;
	libs\bizfacprovs.prg,;
	libs\bizfacprovpr.prg,;
	libs\bizfaccabvalorizacion.prg,;
	libs\bizranking.prg,;
	libs\bizfacartvalorizacion.prg,;
	libs\bizfactotvalorizacion.prg,;
	libs\bizfacprovarti.prg,;
	libs\bizfacprovtotal.prg,;
	libs\bizfacprovtotprov.prg,;
	libs\bizcontador.prg,;
	libs\bizsugajuste.prg,;
	libs\bizajuste.prg,;
	libs\bizajustesug.prg,;
	libs\bizajustetotal.prg,;
	libs\bizajustetotprov.prg,;
	libs\bizajustearti.prg,;
	libs\biznota.prg,;
	libs\biznotatotal.prg,;
	libs\biznotatotalss.prg,;
	libs\biznotatotaliva.prg,;
	libs\biznotamotivo.prg,;
	libs\biznotadoc.prg,;
	libs\bizndncpf.prg,;
	libs\bizndncemp.prg,;
	libs\bizprocautom.prg,;
	libs\bizndncprov.prg,;
	libs\bizajustemotivos.prg,;
	libs\bizmotivoscom.prg,;
	libs\bizsugajustepr.prg,;
	libs\bizgfg.prg,;
	libs\bizgfgpr.prg,;
	libs\bizfaccomprobater.prg,;
	libs\bizcomproterarti.prg,;
	libs\bizcomprotertotal.prg,;
	libs\bizgfgmensual.prg,;
	libs\bizcontadorlegal.prg,;
	libs\bizvalorizaft.prg,;
	libs\bizcierre.prg,;
	libs\bizfacprovrpt.prg,;
	libs\bizestadoscomp.prg,;
	libs\bizparametros.prg,;
	libs\bizparametrosimp.prg,;
	libs\bizprocesarncnd.prg,;
	libs\bizdocapagar.prg,;
	libs\bizcomprotertotalss.prg,;
	libs\bizcomproterdoc.prg,;
	libs\bizparametrospath.prg,;
	libs\biznotaref.prg,;
	libs\bizreferencia.prg,;
	libs\bizconcepprov.prg,;
	libs\biznotarenta.prg,;
	libs\biznotaregiones.prg,;
	libs\bizafiprg1702.prg,;
	libs\bizcomprotermotivo.prg,;
	libs\bizcomprotertotalcont.prg,;
	libs\bizcalculopercepciones.prg,;
	libs\bizvalorizafacturatercero.prg,;
	libs\bizctactecliente.prg,;
	libs\bizctacteclicancel.prg,;
	libs\bizctacteclireemp.prg,;
	libs\bizctacteoff.prg,;
	libs\bizctactecanceloff.prg,;
	libs\bizctactereempoff.prg,;
	libs\bizcomprobatertotaliva.prg,;
	libs\bizfaccomprobaterarti.prg,;
	libs\bizfacaprobacion.prg,;
	libs\bizfacprovtotproviva.prg,;
	libs\bizfacprovtotaliva.prg,;
	libs\bizsapcompenviocab.prg,;
	libs\bizsapcompenviodet.prg,;
	libs\bizsapctacte.prg,;
	libs\bizsapctactecli.prg,;
	libs\bizsapctacteprov.prg,;
	libs\bizajustetotproviva.prg,;
	libs\bizsapcompenvioprovcab.prg,;
	libs\bizsapcompenvioprovdet.prg,;
	libs\bizfacprovtotprovreten.prg,;
	libs\bizretencion.prg,;
	libs\biznotareten.prg,;
	libs\bizimpuestoprov.prg,;
	libs\bizrptdiapago.prg,;
	libs\bizctrldepuracion.prg,;
	generalbiz\libs\cbiz.prg,;
	generalbiz\libs\cbizent.prg,;
	generalbiz\libs\ccmd.prg,;
	generalbiz\libs\cwrapper.prg,;
	generalbiz\libs\dscent.prg,;
	generalbiz\libs\cglobalsvr.prg,;
	generalbiz\libs\bizasccuentajde.prg,;
	generalbiz\libs\bizascsubcuentajde.prg,;
	generalbiz\libs\bizasccuenta.prg,;
	generalbiz\libs\bizascasiento.prg,;
	generalbiz\libs\bizasctipocuenta.prg,;
	generalbiz\libs\creportcom.prg,;
	generalbiz\libs\ccdomail.prg,;
	generalbiz\libs\cbizvaloriza.prg,;
	generalbiz\libs\cbizvalorizamovimiento.prg,;
	generalbiz\libs\bizascasientosap.prg,;
	generalbiz\libs\bizasccuentasap.prg,;
	generalbiz\libs\bizascdatomaestrosap.prg additive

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

return ''
