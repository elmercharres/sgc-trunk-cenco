*******************************************************************************************
*
* 	Facturacion.H
* 	Definiciones de Constantes (Biz e Int)
*
*******************************************************************************************
#include "Libs\FAC_Shared.H"

* -- Decimales para Redondeo
#Define REDONDEO_TOTAL				2  	&& 	Cant. de decimales para totales
#Define REDONDEO_ARTICULO			2  	&& 	Cant. de decimales para articulos
#Define REDONDEO_ART_SAP			3	&&	Cant. de decimales que acepta SAP para artículos

*------------------------------------------------------------------------------------------------------------
*-- 				IVA
*------------------------------------------------------------------------------------------------------------

#Define USUARIO_MIGRACION 			"User_Migracion" 	&& Usuario de Migración 

*------------------------------------------------------------------------------------------------------------
*-- 				IVA
*------------------------------------------------------------------------------------------------------------
#Define CATEGORIA_IVA_EMPRESA		4  	&& 	Cant. de decimales para articulos
#Define RESPONSABLE_INSCRIPTO		4  	&& 	Id Responsable Inscripto
#Define RESPONSABLE_NO_INSCRIPTO	5  	&& 	Id Responsable No Inscripto
#Define IVA_NO_RESPONSABLE			3  	&& 	Id Iva No Responsable 
#Define IVA_EXENTO					2  	&& 	Id Iva Exento
#Define AGENTE_RETENCION			6  	&& 	Id Agente de Retención
#Define RESPONSABLE_MONOTRIBUTO		7  	&& 	Id Responsable Monotributo
#Define CONSUMIDOR_FINAL			1  	&& 	Id Consumidor Final
#Define SUJETO_NO_CATEGORIZADO		8  	&& 	Id Sujeto No Categorizado

*------------------------------------------------------------------------------------------------------------
*-- 				MATERIALIZACION
*------------------------------------------------------------------------------------------------------------

#Define ND_DAIH						1  	&& 	Genera ND Legal
#Define NC_PROVEEDOR				2  	&& 	Espera NC del Proveedor

*------------------------------------------------------------------------------------------------------------
*-- 				INTERCOMPANY
*------------------------------------------------------------------------------------------------------------

#Define EMPRESA_DISCO				1 		&& 	Id de la Empresa "Disco" 
#Define FAC_INTERCO					"FTA" 	&& 	Descrip3 Factura InterCompany 
#Define TIPOCOMPDET_FAC_INTERCO		47 		&& 	IdTipoCompDet Factura InterCompany 
#Define NC_INTERCO					"NAC" 	&& 	Descrip3 Nota de Crédito InterCompany 
#Define TIPOCOMPDET_NC_INTERCO		146 	&& 	IdTipoCompDet Nota de Crédito InterCompany 
#Define CONCEPTO_COMISION			97 		&& 	IdConcepto para la Comisión en InterCompany 
#Define EMPRESA_JUMBO				2 		&& 	Id de la Empresa "Jumbo" 

*------------------------------------------------------------------------------------------------------------
*-- 				Tipos Comprobantes (TipoComp)
*------------------------------------------------------------------------------------------------------------

#Define TIPOCOMP_AJUSTE_BP			56	&&  TipoComp de Ajuste de Boleto de Pago.
#Define TIPOCOMP_PR					15	&& 	TipoComp Partes de Recepción
#Define TIPOCOMP_FACPF				34	&& 	TipoComp Factura Pro-Forma
#Define TIPOCOMP_BOLETOPAGO			16	&& 	TipoComp Boleto de Pago
#Define TIPOCOMP_SUGAJUSTE			36	&&	TipoComp Sugerencia de Ajuste
#Define TIPOCOMPNOTAS_PF			37 	&& 	TipoComp de Notas de Débito Pro-Forma 
#Define TIPOCOMPNOTAS_CREMP			7	&&	TipoComp Notas de Crédito de la Empresa
#Define TIPOCOMPNOTAS_DBEMP			8	&&	TipoComp Notas de Débito de la Empresa
#Define TIPOCOMPNOTAS_CRPROV		38	&&	TipoComp Notas de Crédito del Proveedor
#Define TIPOCOMPNOTAS_DBPROV		39	&&	TipoComp Notas de Débito del Proveedor
#Define TIPOCOMPFACTURAS			5	&& 	TipoComp Facturas de la Empresa
#Define TIPOCOMP_GFG				45	&&	TipoComp Guía Fiscal Ganadera
#Define TIPOCOMP_DEVDECOM			14	&&	TipoComp Devolución Decomiso
#Define TIPOCOMP_ON					30	&&	TipoComp Orden de Negociación
#Define TIPOCOMP_RECTRANSF			18	&&	TipoComp Recepción de Transferencias
#Define TIPOCOMP_TRANSFERENCIA		1	&&	TipoComp Transferencias
#Define TIPOCOMP_OP					40	&&	TipoComp Orden de Pago


*------------------------------------------------------------------------------------------------------------
*--  				Tipos Comprobantes Detalle (TipoCompDet)
*------------------------------------------------------------------------------------------------------------

#Define TIPOCOMPDET_FAENA 				121	&&	TipoCompDet de Partes de Recepción de Faena
#Define TIPOCOMPDET_PF					118	&&	TipoCompDet de Notas de Débito Pro-Forma 
#Define TIPOCOMPDETNOTAS_A				146	&&	TipoCompDet Notas de Crédito A de la Empresa
#Define TIPOCOMPDETNOTAS_B				147	&&	TipoCompDet Notas de Crédito B de la Empresa
#Define TIPOCOMPDETNOTAS_C				148	&&	TipoCompDet Notas de Crédito C de la Empresa
#Define TIPOCOMPDETNOTASDEB_A			149	&&	TipoCompDet Notas de Débito A de la Empresa
#Define TIPOCOMPDETNOTASDEB_B			150	&&	TipoCompDet Notas de Débito B de la Empresa
#Define TIPOCOMPDETNOTASDEB_C			151	&&	TipoCompDet Notas de Débito C de la Empresa
#Define TIPOCOMPDETFACTURAS_A			47	&&	TipoCompDet Facturas A de la Empresa
#Define TIPOCOMPDETFACTURAS_B			48	&&	TipoCompDet Facturas B de la Empresa
#Define TIPOCOMPDETFACTURAS_C			49	&&	TipoCompDet Facturas C de la Empresa
#Define TIPOCOMP_AJ						24	&&	TipoCompDet Ajuste Manual
#Define TIPOCOMPDET_SUGAJUSTE			117	&&	TipoCompDet Sugerencia de Ajuste
#Define TIPOCOMPDETASOC_SUGAJUSTE		166	&&	TipoCompDetAsoc Sugerencia de Ajuste (Motivos)
#Define TIPOCOMPDET_GFG 				140	&&	TipoCompDet Guía Fiscal Ganadera Diaria 
#Define TIPOCOMPDET_GFM 				145	&&	TipoCompDet Guía Fiscal Ganadera Mensual
#Define TIPOCOMPDET_NOTAS_PF_NDM		170	&&	TipoCompDet Débito Pro-Forma Manual
#Define TIPOCOMPDET_NOTAS_PF_NDOC		171	&&	TipoCompDet Débito Pro-Forma Desc. en OC
#Define TIPOCOMPDET_NOTAS_PF_NDBP		172	&&	TipoCompDet Débito Pro-Forma por Dif. en BP
#Define TIPOCOMPDET_NOTAS_PF_NDV		173	&&	TipoCompDet Débito Pro-Forma por Dev.Dec.
#Define TIPOCOMPDET_NOTAS_PF_NDON		174	&&	TipoCompDet Débito Pro-Forma por ON
#Define TIPOCOMPDET_NOTAS_PF_NDD		175	&&	TipoCompDet Débito Pro-Forma por Descarga
#Define TIPOCOMPDET_NOTAS_PF_NDC		176	&&	TipoCompDet Débito Pro-Forma por Desc. Caja

*------------------------------------------------------------------------------------------------------------
*-- 						Estados 
*------------------------------------------------------------------------------------------------------------

* -- Estados General
#Define ESTADO_ACTIVA          			"A"
#Define ESTADO_INACTIVA        			"I"

* -- Estados Proforma
#Define ESTADO_PF_PENDIENTE      		"P"
#Define ESTADO_PF_ANULADA        		"I"
#Define ESTADO_PF_ASOCIADA        		"A"

* -- Estados Factura del Proveedor (Boleto de Pago)
#Define ESTADO_BP_CORRECTO      		"C"
#Define ESTADO_BP_CORRECTOAJUSTE  		"M"
#Define ESTADO_BP_PENDIENTEAJUSTE 		"P"
#Define ESTADO_BP_PENDIENTEACEP			"E"
#Define ESTADO_BP_PENDIENTECONF 		"N"
#Define ESTADO_BP_ANULADO        		"A"

* -- Estados Sugerencia de Ajuste
#Define ESTADO_SUGAJ_PENDIENTE    		"P"
#Define ESTADO_SUGAJ_RECHAZADA   		"R"
#Define ESTADO_SUGAJ_ACEPTADA    		"A"


* -- Estados Guía Fiscal Ganadera
#Define ESTADO_GFG_PENDIENTE       		"P"
#Define ESTADO_GFG_GENERADA       		"G"


* -- Estados NDNC
#Define ESTADO_NDNC_PENDIENTE      		"P"
#Define ESTADO_NDNC_GENERADA        	"G"
#Define ESTADO_NDNC_PEND_COMPRAS       	"P"
#Define ESTADO_NDNC_PEND_FACTURACION   	"L"
#Define ESTADO_NDNC_PEND_IMPUESTOS     	"K"
#Define ESTADO_NDNC_PEND_INDIV     		"I"
#Define ESTADO_NDNC_ANULADA				"N"

* -- Estados Facturas a Terceros
*-* EN FAC_SHARED.H

* -- Estados de la estructura SAP de sugerencia
#Define ESTADO_PENDIENTE_ENVIO			"P"
#Define ESTADO_ENVIADO					"E"
#Define ESTADO_TELEGRAMA				"T"
#Define ESTADO_JUMBO					"J"
#Define ESTADO_GENERADA					"G"



*------------------------------------------------------------------------------------------------------------
*-- 				Formatos de Impresión (FmaImpresion)
*------------------------------------------------------------------------------------------------------------

#Define FMAIMPRESION_SINNUMERAR			1	&& 	Pre-Impresos Sin Numerar
#Define FMAIMPRESION_NUMERADOS			2	&& 	Pre-Impresos Numerados   
#Define FMAIMPRESION_PORSISTEMA			3	&& 	Impresión por Sistema        

*------------------------------------------------------------------------------------------------------------
*--                                   OTROS
*------------------------------------------------------------------------------------------------------------

* -- Tipos de Centros de Costo
#Define CC_FRIGORIFICO          			"F"

* -- Conceptos Impuestos
#Define CONCEPTO_MAXIMO_IMPUESTOS  			100
#Define CONCEPTO_MINIMO_IMPUESTOS		   2000
#Define CONCEPTO_COMISION_FAENA				 98
#Define CONCEPTO_YERBAMATE					 66
#Define CONCEPTO_PERCEP_IIBB_BSAS			 17
#Define CONCEPTO_PERCEP_IIBB_CERVEZA		 20	

* -- Tipos de Presentación Guía Fiscal Ganadera Mensual
#Define TIPOPRES_ORIGINAL          			"O"
#Define TIPOPRES_RECTIFICATIVA				"R"

* -- Tipos de Ajuste
#Define TIPO_AJUSTE_CANTIDAD       			"C"
#Define TIPO_AJUSTE_TOTALES       			"T"

*--- Estados de los comprobantes
#Define ESTADO_ANUL				"Anulado"
#Define ESTADO_CANCEL			"Pagado"
#Define ESTADO_LIB				"Liberado para el pago"
#Define ESTADO_PARCIAL			"Pagado Parcialmente"
#Define ESTADO_PENDFACT			"Pendiente de Facturación"
#Define ESTADO_FACT				"Facturado"			
#Define ESTADO_PEND				"Pendiente"

* -- Perioricidad de Cuotas de ON
#Define PERIODOAE_QUINCENA		 			  3
#Define PERIODOAE_MESES						  4

*------------------------------------------------------------------------------------------------------------
*-- 				Interfaz Libro IVA
*------------------------------------------------------------------------------------------------------------

#Define LIC_MAXREG_MSGBT			3000	&& 	Cantidad máxima de registros de Compras por Mensage a BizTalk
#Define LIV_MAXREG_MSGBT			3000	&& 	Cantidad máxima de registros de Ventas por Mensage a BizTalk

*------------------------------------------------------------------------------------------------------------
*-- 				Procesos Automáticos
*------------------------------------------------------------------------------------------------------------

#Define REGISTROS_PROCESAR_NDV		50		&&  Cantidad máxima de devoluciones a procesar por transaccion
#Define TIMEOUT_PARA_HORA			3000	&&  Cantidad máxima de segundos que puede estar vivo un proceso automatico con recurrecia horaria
#Define TIMEOUT_PARA_15MIN			750		&&  Cantidad máxima de segundos que puede estar vivo un proceso automatico con recurrecia cada cuarto de hora

*------------------------------------------------------------------------------------------------------------
*-- 				Defaults Impositivos generacion de ND
*------------------------------------------------------------------------------------------------------------

#Define TIPOIMP_IVA_COMPRAS			1		&&  idImpTipo de IVA Compras
#Define TIPOIMP_IVA_VENTAS			2		&&  idImpTipo de IVA Ventas
#Define TIPOIMP_IVA_COMPRAS_EX		1		&&	IdImp del Iva Compras Exento
#Define TIPOIMP_IVA_VENTAS_EX		1		&&	IdImp del Iva Ventas Exento

* -- Percepciones a Clientes 
#DEFINE PERCEP_IVA_CLI				49		&& IdImpTipo de Percepción IVA (para Clientes)
#DEFINE PERCEP_IIBB_BSAS_CLI		46		&& IdImpTipo de Percepción IIBB Bs. As (para Clientes)
#DEFINE PERCEP_IIBB_MZA_CLI			48		&& IdImpTipo de Percepción IIBB Mendoza (para Clientes)
#DEFINE PERCEP_IIBB_SGO_CLI			45		&& IdImpTipo de Percepción IIBB Sgo. Del Estero (para Clientes)
#DEFINE PERCEP_IIBB_SLUIS_CLI		47		&& IdImpTipo de Percepción IIBB San Luis (para Clientes)

* -- Impuestos para Servicios
#DEFINE IVA_SERVICIO				70		&& IdImpTipo del IVA para Servicios

* -- Clave de contabilizacion para informar los asientos contables a SAP
#DEFINE CLAVECONT_PROVEED_DEBE		21		&& ClaveCont Debe (sólo para la cuenta proveedores)
#DEFINE CLAVECONT_PROVEED_HABER		31		&& ClaveCont Haber (sólo para la cuenta proveedores)
#DEFINE CLAVECONT_NOPROVEED_DEBE	40		&& ClaveCont Debe (cualquier cuenta menos proveedores)
#DEFINE CLAVECONT_NOPROVEED_HABER	50		&& ClaveCont Haber (cualquier cuenta menos proveedores) 

* -- Tipos de Comprobante del Regimen 1575 
#Define COMP_FACM					92
#Define COMP_FACACBU				93
#Define COMP_NCP_FACM				96
#Define COMP_NCP_FACACBU			97
#Define COMP_NDP_FACM				98
#Define COMP_NDP_FACACBU			99

*-- IdImpTipo de las Retenciones
#Define RET_IVA						6
#Define RET_IVA2					23
#Define RET_IVAGYL					24
#Define RET_GCIAS_CENT				25
#Define RET_GCIAS_DESCENT			29
#Define RET_IVA_MERCOSUR			62
#Define RET_IVA_MERCOSUR2			63
#Define RET_IIBB_SANJUAN			33
#Define RET_IIBB_LOTEHOGAR			34
#Define RET_IIBB_CAPFED				26
#Define RET_IIBB_SALTA				61
#Define RET_GCIAS_FACM				39
#Define RET_IIBB_CBA				28
#Define RET_IIBB_MUNCBA				38
#Define RET_IVA_FACM				40
#Define RET_IIBB_MZA				32
#Define RET_SUSS_RG1784				67
#Define RET_IIBB_PARANA				77
#Define RET_IIBB_FONDOPROMOCION		78
#Define RET_GCIAS_GYL				88
#Define RET_IIBB_TUC_SINSEDE 		4
#Define RET_IIBB_TUC 				31
#Define RET_IIBB_TUC_RESTO 			41
#Define RET_IIBB_TUC_RESTO_IDIMP 	1
#Define RET_IIBB_TUC_SININSCRIP 	3
#Define RET_IIBB_STAFE 				68

*-- IdOrdenes provinciales
#Define IDORDEN_CBA					75095
#Define IDORDEN_CAPFED				59650
#Define IDORDEN_TUC 				196758
#Define IDORDEN_STAFE 				172357

* -- Clave de las cuentas SAP
#DEFINE CUENTASAP_IMP_INT_NAC		190		&& Cuenta SAP correspondiente a los impuestos internos nacionales.
#DEFINE CUENTASAP_IMP_INT_IMP		191		&& Cuenta SAP correspondiente a los impuestos internos importados.
#DEFINE CUENTASAP_GCIA_DESCARGA		265		&& Cuenta SAP correspondiente a las ganancias por descarga.
#DEFINE CUENTASAP_GTOS_VARIOS		308		&& Cuenta SAP correspondiente a gastos varios.
#DEFINE CUENTASAP_BONIFICACIONES	3		&& Cuenta SAP correspondiente a bonificaciones.
#DEFINE CUENTASAP_CTA_CONTROL		335		&& Cuenta SAP correspondiente a la cuenta control.
#DEFINE CUENTASAP_AJUSTE_BP			321		&& Cuenta SAP correspondiente a ajuste cuadratura compras.
#DEFINE CUENTASAP_IVA_21			174		&& Cuenta SAP correspondiente a ajuste al IVA 21%.
#DEFINE CUENTASAP_IVA_105			347		&& Cuenta SAP correspondiente a ajuste al IVA 10,5%.
#DEFINE CUENTASAP_COMISION_FAENA	701		&& Cuenta SAP correspondiente a Comisión Faena.

* -- Códigos de IdImpTipo
#DEFINE IDIMPTIPO_IMP_INT_NAC		3		&& IdImpTipo correspondiente a impuestos internos nacionales.

* -- Nro de IDOC de SAP 
#DEFINE IDOC_SAP_FACTURA_CORRECTA		113	
#DEFINE IDOC_SAP_FACTURA_AJUSTE_AUTOM	990	
#DEFINE IDOC_SAP_FACTURA_AJUSTE_MANUAL	989	
#DEFINE IDOC_SAP_ND_PROVEEDOR			985
#DEFINE IDOC_SAP_ND_DEVOLUCION			3	
#DEFINE IDOC_SAP_ND_AJUSTE				2	
#DEFINE IDOC_SAP_ND_DESCARGA			162	











