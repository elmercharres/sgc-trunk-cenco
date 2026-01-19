********************************************************************************************************
*
* Facturacion.H
* Definiciones de Constantes (Biz e Int)
*
********************************************************************************************************

#include "Libs\FAC_Shared.H"

* -- Decimales para Redondeo
#Define REDONDEO_TOTAL				2  	&& 	Cant. de decimales para totales

#Define REDONDEO_ARTICULO			4  	&& 	Cant. de decimales para articulos

#Define REDONDEO_ART_SAP			3	&&	Cant. de decimales que acepta SAP para artículos

* -- Registros a Procesar en NDON 
#Define REGISTROS_PROCESAR_NDON		50  && 	Cant. de registros a procesar en NDON

#Define REGISTROS_PROCESAR_NDV		50  && 	Cant. de registros a procesar en NDV

#Define CONCEPTO_COMISION			97 	&& 	IdConcepto para la Comisión en InterCompany 

*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
*-- 				Tipos Comprobantes (TipoComp)
*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

#Define TIPOCOMP_AJUSTE_BP			56	&& TipoComp de Ajuste de Boleto de Pago.

#Define TIPOCOMP_PR					15  	&& 	TipoComp Partes de Recepción

#Define TIPOCOMP_OP					40		&& 	TipoComp OP

#Define TIPOCOMP_FACPF				34  	&& 	TipoComp Factura Pro-Forma

#Define TIPOCOMP_BOLETOPAGO			16 	&& 	TipoComp Boleto de Pago

#Define TIPOCOMP_SUGAJUSTE			36	&&	TipoComp Sugerencia de Ajuste

#Define TIPOCOMPNOTAS_PF			37 	&& 	TipoComp de Notas de Débito Pro-Forma 

#Define TIPOCOMPNOTAS_CREMP			7	&&	TipoComp Notas de Crédito de la Empresa

#Define TIPOCOMPNOTAS_DBEMP			8	&&	TipoComp Notas de Débito de la Empresa

#Define TIPOCOMPNOTAS_CRPROV		38	&&	TipoComp Notas de Crédito del Proveedor

#Define TIPOCOMPNOTAS_DBPROV		39	&&	TipoComp Notas de Débito del Proveedor

#Define TIPOCOMPFACTURAS			5	&& 	TipoComp Facturas de la Empresa

#Define TIPOCOMP_GFG				45	&&	TipoComp Guía Fiscal Ganadera

#Define TIPOCOMP_DEVDECOM			14	&&	TipoComp Devolución/Decomiso

#Define TIPOCOMP_AJUSTEREC			2	&&	TipoComp Ajsutes por Recepcion

#Define TIPOCOMP_BDP				40	&&	TipoComp Boleto de Pago

*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
*--  				Tipos Comprobantes Detalle (TipoCompDet)
*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

#Define TIPOCOMPDET_FAENA 				121	&&	TipoCompDet de Partes de Recepción de Faena

#Define TIPOCOMPDET_PF					118	&&	TipoCompDet de Notas de Débito Pro-Forma 

#Define TIPOCOMPDETNOTAS_A				146	&&	TipoCompDet Notas de Crédito A de la Empresa

#Define TIPOCOMPDETNOTAS_B				147	&&	TipoCompDet Notas de Crédito B de la Empresa

#Define TIPOCOMPDETNOTAS_C				148	&&	TipoCompDet Notas de Crédito C de la Empresa

#Define TIPOCOMP_AJ						24	&&	TipoCompDet Ajuste Manual

#Define TIPOCOMPDET_SUGAJUSTE			117	&&	TipoCompDet Sugerencia de Ajuste

#Define TIPOCOMPDETASOC_SUGAJUSTE		166	&&	TipoCompDetAsoc Sugerencia de Ajuste

#Define TIPOCOMPDET_GFG 				140	&&	TipoCompDet Guía Fiscal Ganadera Diaria 

#Define TIPOCOMPDET_GFM 				145	&&	TipoCompDet Guía Fiscal Ganadera Mensual

#Define TIPOCOMPDET_NOTAS_PF_NDM		170	&&	TipoCompDet Débito Pro-Forma Manual

#Define TIPOCOMPDET_NOTAS_PF_NDOC		171	&&	TipoCompDet Débito Pro-Forma Desc. en OC

#Define TIPOCOMPDET_NOTAS_PF_NDBP		172	&&	TipoCompDet Débito Pro-Forma por Dif. en BP

#Define TIPOCOMPDET_NOTAS_PF_NDV		173	&&	TipoCompDet Débito Pro-Forma por Dev.Dec.

#Define TIPOCOMPDET_NOTAS_PF_NDON		174	&&	TipoCompDet Débito Pro-Forma por ON

#Define TIPOCOMPDET_NOTAS_PF_NDD		175	&&	TipoCompDet Débito Pro-Forma por Descarga

#Define TIPOCOMPDET_NOTAS_PF_NDC		176	&&	TipoCompDet Débito Pro-Forma por Desc. Caja

#Define TIPOCOMPDET_DEVOLUCION 			40	&&	TipoCompDet de Devolucion

#Define TIPOCOMPDET_DECOMISO 			164	&&	TipoCompDet de Decomisos al Proveedor

#Define TIPOCOMPDET_RECIBO_FC_B			68	&&	TipoCompDet de Recibo Factura B

#Define TICKET_FACTURA_A				70	&&	TipoCompDet de Ticket Factura A

#Define TICKET_FACTURA_B				71	&&	TipoCompDet de Ticket Factura B

#Define TICKET_FACTURA_C				72	&&	TipoCompDet de Ticket Factura C

#Define TIPOCOMP_RECEP					18	&&	TipoComp Recepción de Transferencias

#Define TIPOCOMP_TRANSF					1	&&	TipoComp de Transferencias

#Define TIPOCOMPDET_FACTURA_A			103	&&	TipoCompDet Factura A

#Define TIPOCOMPDET_FACTURA_B			104	&&	TipoCompDet Factura B

#Define TIPOCOMPDET_FACTURA_C			105	&&	TipoCompDet Factura C

#Define TIPOCOMPDET_RECIBOFAC_A			106	&&	TipoCompDet Recibo Factura A

#Define TIPOCOMPDET_RECIBOFAC_B			107	&&	TipoCompDet Recibo Factura B

#Define TIPOCOMPDET_RECIBOFAC_C			108	&&	TipoCompDet Recibo Factura C

#Define TIPOCOMPDET_TICKETFAC_A			109	&&	TipoCompDet Ticket Factura A

#Define TIPOCOMPDET_TICKETFAC_B			110	&&	TipoCompDet Ticket Factura B

#Define TIPOCOMPDET_TICKETFAC_C			111	&&	TipoCompDet Ticket Factura C

#Define TIPOCOMPDETNOTACR_A_PROV		50	&&	Nota de Credito A (Proveedor)

#Define TIPOCOMPDETNOTACR_B_PROV		51	&&	Nota de Credito B (Proveedor)

#Define TIPOCOMPDETNOTACR_C_PROV		52	&&	Nota de Credito C (Proveedor)

#Define TIPOCOMPDETNOTACR_M_PROV		96	&&	Nota de Credito M (Proveedor)

#Define TIPOCOMPDETNOTACR_U_PROV		97	&&	Nota de Credito A con CBU (Proveedor) 

#Define TIPOCOMPDETNOTADB_A_PROV		53	&&	Nota de Debito A (Proveedor)

#Define TIPOCOMPDETNOTADB_B_PROV		54	&&	Nota de Debito B (Proveedor)

#Define TIPOCOMPDETNOTADB_C_PROV		55	&&	Nota de Debito C (Proveedor)

#Define TIPOCOMPDETNOTADB_M_PROV		98	&&	Nota de Debito M (Proveedor)

#Define TIPOCOMPDETNOTADB_U_PROV		99	&&	Nota de Debito A con CBU (Proveedor) 

#Define TIPOCOMPDETBP_FTC				46	&&	Factura C

#Define TIPOCOMPDETBP_RFC				69	&&	Recibo Factura C

#Define TIPOCOMPDETBP_TFC				72	&&	Ticket Factura C 

#Define TIPOCOMPDETBP_FC				46	&&	Factura C 

*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
*-- 						Estados 
*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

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

* -- Estados Facturas a Terceros
*-* EN FAC_SHARED.H


*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
*-- 				Formatos de Impresión (FmaImpresion)
*------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

#Define FMAIMPRESION_SINNUMERAR			1	&& 	Pre-Impresos Sin Numerar

#Define FMAIMPRESION_NUMERADOS			2	&& 	Pre-Impresos Numerados   

#Define FMAIMPRESION_PORSISTEMA			3	&& 	Impresión por Sistema        


*--------------------------------------------------------------------------------------
*--                                   OTROS
*--------------------------------------------------------------------------------------

* -- Tipos de Centros de Costo
#Define CC_FRIGORIFICO          			"F"
#Define CC_FRIGORIFICOTER          			"R"

* -- Conceptos Impuestos
#Define CONCEPTO_MAXIMO_IMPUESTOS  			100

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
#Define ESTADO_VIGENTE			"Vigente"

#Define MALCALCULOXPD			"Debido a que el CC es de tipo PD, la cantidad ingresada debe ser multipo de UxB"

* -- Tipos de Motivos de Notas
#Define TIPOMOTIVO_MANUAL				"M"
#Define TIPOMOTIVO_AUTOM_DOC			"D"
#Define TIPOMOTIVO_AUTOM_ON				"N"

#Define TIPOOC_PROVEEDOR				11 	 	&& 	Tipo de OC de Proveedor
#Define TIPOOC_HACIENDA					6 	 	&& 	Tipo de OC de Hacienda en pie
#Define TIPOOC_CONSIG_A					2		&& 	Tipo de OC en Consignacion Abierta
#Define TIPOOC_CONSIG_C					9		&& 	Tipo de OC de Consignacion Cerrada


* -- Tipos para generación de archivo SMERCADO.txt para AFIP
#Define TIPO_FORM_SMERCADO				"639"
#Define TIPO_REGISTRO1					"1"
#Define TIPO_REGISTRO2					"2"
#Define TIPO_REGISTRO3					"3"
#Define TIPO_REGISTRO4					"4"

* -- Tipo para Categoria frente al IVA
#Define CAT_IVA_DAIH					4
#Define CAT_IVA_RNI						5


* Estados de las Ordenes de Pago
#Define ESTADO_ANULADA         			"A"

* Estados de los Medios de Pago de las OP
#Define ESTADO_ASIGNADO_BANCO  			"A"
#Define ESTADO_EMTIDO 		   			"E"
#Define ESTADO_CONFIRMADO	   			"C"
#Define ESTADO_REEMPLAZADO	   			"R"
#Define ESTADO_INGRESADA_CONSTANCIA   	"I"
