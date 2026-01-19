* BizEnt.H
* Definiciones para entidades

*-- Tipos de validacion
#Define beTipoValModi 1  && todos los registros son modificaciones   
#Define beTipoValInse 2  && todos los registros son inserciones

*-- Cant. parametros universales en stored proc
#Define beCantParSpUniv  4

*-- Valores posibles para transactionConfig:
#Define CSC_NoTransaction					0	&& Not Supported
#Define CSC_IfContainerIsTransactional		1	&& Supported
#Define CSC_CreateTransactionIfNecessary	2	&& Required
#Define CSC_NewTransaction					3	&& Required New

*-- Valores posibles para isolationLevel:
#Define COMAdminTxIsolationLevelAny              0
#Define COMAdminTxIsolationLevelReadUnCommitted  1
#Define COMAdminTxIsolationLevelReadCommitted    2
#Define COMAdminTxIsolationLevelRepeatableRead   3
#Define COMAdminTxIsolationLevelSerializable     4

******************************
