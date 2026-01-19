*  Program...........: INTL.PRG
#Define ccProgramName   "Steven Black's INTL Toolkit for Visual FoxPro"
*  Version...........:
#Define ccMajorVersion "5"
#Define ccRevision     "00"
#Define ccBuild        "179"
#Define ccDate         "August 16 1997"
*  Author............: Steven M. Black
*} Project...........: INTL for Visual FoxPro
*  Created...........: 04/30/93
*  Copyright.........: (c) Steven Black Consulting /UP! 1993-1996
*
*                 All World Rights Reserved.
*
*      By using this software, you agree to use INTL and
*      related tools for your personal use only, after having
*      paid for a license to use INTL, and not to duplicate
*      or distribute INTL and related tools to anyone or any
*      other party without the consent of Steven Black.
*
*              ===>  Single developer version  <====
*
*      You must purchase one copy of INTL for each developer
*      in your development group.
*
*) Description.......: Multilingual Visual FoxPro tools and classes
*)
*)  Visual FoxPro WIN MAC
*)  =====================
*)     INTL class hierarchy
*)     Menu driver for GENMENUX
*
*  Calling Samples...:
*
*    Visual FoxPro
*    =============
*      *  Forms:
*
*               SET PROC TO INTL ADDITIVE
*
*               _SCREEN.ADDOBJECT( "oINTL", "INTL", "German")
*               _SCREEN.oINTL.Localize( THISFORM)
*               ...
*               _SCREEN.oINTL.SetLanguage( "Spanish")
*               _SCREEN.oINTL.Localize( THISFORM)
*               ...
*               _SCREEN.oINTL.Localize( THISFORM, "French")
*               ....
*
*      *  Menus: Called by GENMENUX as follows:
*               1. _GENMENU=<path>\GENMENUX.PRG
*               2. "*:MNXDRV2 INTL" in menu setup snippet
*                   or with "_MNXDRV2=INTL" in CONFIG.FPx
*
*  Parameter List....:
*  Returns...........: Nothing
*  Major change list.: See "INTL Revision Notes" below
*  Disabilities......: None
*  Notes.............:
*-- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*******************************************************************************
*-- Default language behavior
*******************************************************************************
*-- cMylang must be PROPER()!
*-- Change this #DEFINE as appropriate
#Define ccDefaultLanguage       "Orig"
#Define ccDefaultLanguageField  "cOrig"
#Define ccDefaultLocale         "Default"
#Define ccDefaultStringsTable   ""
#Define ccMyLang                "English"
#Define ccMyLocale              "Default"
#Define clDefaultRightToLeft    .F.

*******************************************************************************
*-- Timing behavior
*******************************************************************************
*?  Note: Visual INTL is Run=Time only for now
#Define cLocalize       "Run"
* #DEFINE cLocalize     "Generate"

*******************************************************************************
*-- String resource limit
*******************************************************************************
*-- Width of the localized string fields in STRINGS -- used when INTL needs
*-- to create thr STRINGS.DBF table
#Define cnStringWidth   "120"

*******************************************************************************
*-- Mapping properties to classes
*******************************************************************************
*?  When VFP gets better at array-member speed, encoding
*?  the following into structures may be best.  However, for now...
*?  Note: No changes for 5.0 from 3.0
#Define ccBoundColumns     "COMBOBOX LISTBOX "
#Define ccCaptions         "CHECKBOX COMMANDBUTTON FORM HEADER LABEL "+ ;
	"OPTIONBUTTON PAGE TOOLBAR "

#Define ccContainers       "COLUMN COMMANDGROUP CONTAINER CUSTOM FORM "+;
	"FORMSET GRID OPTIONGROUP PAGE PAGEFRAME TOOLBAR "

#Define ccControlSources   "COLUMN COMBOBOX EDITBOX SPINNER TEXTBOX "
#Define ccCurrencies       "EDITBOX SPINNER TEXTBOX "
#Define ccDisabledPictures "CHECKBOX COMMANDBUTTON OPTIONBUTTON "
#Define ccDownPictures     "COMMANDBUTTON OPTIONBUTTON "
#Define ccDragIcons        "CHECKBOX COMBOBOX COMMANDBUTTON COMMANDGROUP "+ ;
	"CONTAINER CONTROL EDITBOX GRID IMAGE "+ ;
	"LABEL LISTBOX OPTIONBUTTON OPTIONGROUP " + ;
	"PAGE SHAPE SPINNER TEXTBOX "

#Define ccDynamicFonts     "COLUMN "
#Define ccFonts            "CHECKBOX COLUMN COMBOBOX COMMANDBUTTON EDITBOX "+ ;
	"FORM GRID HEADER LABEL LISTBOX OPTIONBUTTON "+ ;
	"PAGE SPINNER TEXTBOX "

#Define ccHelp             "CHECKBOX COMBOBOX COMMANDBUTTON COMMANDGROUP "+ ;
	"EDITBOX FORM GRID IMAGE LABEL LINE LISTBOX "+ ;
	"OLEBOUNDCONTROL OLECONTAINER OPTIONBUTTON "+ ;
	"OPTIONGROUP PAGE SHAPE SPINNER TEXTBOX TOOLBAR "

#Define ccIcons            "FORM "

*?///////////////////////////////////////////////////////////////////////////
*? Performance note: For slightly better performance, Comment the line below
*? if your application isn't destined for Hebrew or Arabic localizations
#Define ccHebrewArabic "<<=== COMMENT ME FOR BETTER PREFORMANCE"

#Ifdef ccHebrewArabic
	#Define ccIgnoreables      "DATAENVIRONMENT " + ;
		"FORMSET "
	#Define ccNoRightToLeft    "FORM FORMSET PAGE CUSTOM TOOLBAR "
#Else
	#Define ccIgnoreables      "COMMANDGROUP DATAENVIRONMENT OPTIONGROUP " + ;
		"FORMSET LINE PAGEFRAME "
#Endif
*?////////////////////////////////////////////////////////////////////////////

#Define ccInputMasks       "SPINNER TEXTBOX "

#Define ccPictures         "CHECKBOX COMBOBOX COMMANDBUTTON CONTROL "+ ;
	"FORM IMAGE LISTBOX OPTIONBUTTON PAGE "

#Define ccRecordSources    "GRID "
#Define ccRowSources       "COMBOBOX LISTBOX "
#Define ccStatusBarTexts   "CHECKBOX COMBOBOX COMMANDBUTTON EDITBOX GRID "+ ;
	"LISTBOX OPTIONBUTTON SPINNER TEXTBOX "

#Define ccToolTips         "CHECKBOX COMBOBOX COMMANDBUTTON EDITBOX GRID "+ ;
	"LISTBOX OPTIONBUTTON SHAPE SPINNER TEXTBOX "

*******************************************************************************
*-- Mapping classes to broad categories
*******************************************************************************
#Define ccCaptionObjects   ccCaptions+ ccToolTips+ ccStatusBarTexts
#Define ccDataObjects      ccBoundColumns+ ccControlSources+ ccInputMasks+ ;
	ccRowSources+ ccRecordSources
#Define ccPictureObjects   ccDisabledPictures+ ccDownPictures+ ccDragIcons+ ;
	ccIcons+ ccPictures

*******************************************************************************
*-- Mapping default strategies to generic engines
*******************************************************************************
#Define INTERFACE_UNKNOWN     "Unknown"
#Define IID_ABSTRACT          "cINTLAbstract"
#Define IID_MEMENTO           "cINTLMemento"
#Define IID_DECORATOR         "cINTLDecorator"
#Define IID_INTL              "Intl"
#Define IID_STRING_STRATEGY   "cINTLString"
#Define IID_CURRENCY_STRATEGY "cINTLCurrency"
#Define IID_PICTURE_STRATEGY  "cINTLPicture"
#Define IID_DATA_STRATEGY     "cINTLData"
#Define IID_RIGHTTOLEFT_STRATEGY "cINTLRightToLeft"
#Define MEMENTO_ELEMENTS       5

*******************************************************************************
*-- Operational helpers
*******************************************************************************
#Define INTL_HOOK_TEST        ! ISNULL( THIS.oHook) AND ;
	TYPE ("THIS.oHook.INTL_Abstract_ID") <> "U"

External array laObj

*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L A b s t r a c t
* Purpose..: This class serves to define the interface for the whole INTL class
*            hierarchy.  Not designed to be instantiated directly.
* Version..: March 25 1996
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLAbstract AS Line
*-- Abstract Properties
	oLogicalParent  = .NULL.
	oHook           = .NULL.

*-- Exposed Properties
	INTL_Abstract_ID= "Visual INTL"      && Class signature, don't change.
	Name            = "cINTLAbstract"    && Identifyer, don't change.

*-- Protected Properties
	Protected Visible, cMajorVersion, cRevision, cBuild, cDate
	cMajorVersion= ccMajorVersion
	cRevision    = ccRevision
	cBuild       = ccBuild
	cDate        = ccDate
	cType        = "Abstract"
	Visible= .F.

*-- Concrete methods
*====================================
*-- cINTLAbstract::GetLogicalParent()
*====================================
* Returns the logical parent.
* Not Hooked
*
	Function GetLogicalParent()
		Return THIS.oLogicalParent

*====================================
*-- cINTLAbstract::GetHook()
*====================================
* Returns an object reference to the hook member.
* Not Hooked
*
	Function GetHook()
		Return THIS.oHook

*====================================
*-- cINTLAbstract::GetType()
*====================================
* Returns the object's type
* Not Hooked
*
	Function GetType()
		Return THIS.cType

*====================================
*-- cINTLAbstract::IsINTLClass( o)
*====================================
* Returns logical true if the passed parameter
* is an object of the INTL Class.
* Not hookable.
*
	Function IsINTLClass( toPassed)
		Return TYPE( "toPassed.INTL_Abstract_ID")<> "U"

*====================================
*-- cINTLAbstract::SetLogicalParent( o)
*====================================
*  Sets the logical parent property of a
*  given INTL object.
*  Not hookable.
*
	Function SetLogicalParent( toParent)
		Local llRetval
		llRetval=.F.

		If ISNULL( toParent)
			This.oLogicalParent= .NULL.
			llRetval= .T.
		Endif
		If !llRetval AND TYPE( "toParent")= "O"
			This.oLogicalParent= toParent
			llRetval= .T.
		Endif
		Return llRetval

*-- Abstract methods
*====================================
*-- cINTLAbstract::AdornMemento( o)
*====================================
* Puts an INTL memento in oMementoHolder
* Not Hookable
*
	Function AdornMemento( oMementoHolder)
		Return .NULL.

*====================================
*-- cINTLAbstract::alang( a)
*====================================
* Fills an array with the currently supported languages.
* Hookable.
*
	Function aLang( taArray)
		If INTL_HOOK_TEST
			Return THIS.oHook.alang( @taArray)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::aStrat( an)
*====================================
* Fills an array with the names of the loaded strategies
* in their execution order.
* Hookable.
*
	Function aStrat( taArray, tnType)
		If INTL_HOOK_TEST
			Return THIS.oHook.aStrat( @taArray, @tnType)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::CreateStrategyCDX
*====================================
* Rebuild the strategy's resource index.
* Hookable.
*
	Function CreateStrategyCDX()
		If INTL_HOOK_TEST
			Return THIS.oHook.CreateStrategyCDX()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::CreateStrategyTable( c)
*====================================
	Function CreateStrategyTable( tcPassed)
* Creates the strategy's resource table
* Hookable.
*
		If INTL_HOOK_TEST
			Return THIS.oHook.CreateStrategyTable( @tcPassed)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetAlias()
*====================================
* Return the resource alias, if applicable
* Hookable.
*
	Function GetAlias()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetAlias()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::Execute( xx)
*====================================
* Execute this object's primitive assignment
* Hookable.
*
	Function Execute( lxPassedn, txPassed2)
		If INTL_HOOK_TEST
			Return THIS.oHook.Execute( @lxPassed, @txPassed2)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetConfig()
*====================================
	Function GetConfig()
* Return configuration integer
* Hookable.
*
		If INTL_HOOK_TEST
			Return THIS.oHook.GetConfig()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetConversion( cxx)
*====================================
* Return a conversion factor
* Hookable.
*
	Function GetConversion( tcLocale, txOther1, txOther2)
		If INTL_HOOK_TEST
			Return THIS.oHook.GetConversion( @tcLocale, @txOther1, @txOther2)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetExplicit()
*====================================
* Return the current explicit mode setting.
* Hookable.
*
	Function GetExplicit()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetExplicit()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetLanguage()
*====================================
* Return the current localization language
* Hookable.
*
	Function GetLanguage()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetLanguage()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetLocale()
*====================================
* Return the current localization locale
* Hookable.
*
	Function GetLocale()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetLocale()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetRightToLeft()
*====================================
* Return the current Right To Left localization setting
* Hookable.
*
	Function GetRightToLeft()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetRightToLeft()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetStrategy( cx)
*====================================
* Return a strategy object for a given strategy alias
* Hookable.
*
	Function GetStrategy( tcService, txOther)
		If INTL_HOOK_TEST
			Return THIS.oHook.GetStrategy( @tcService, @txOther)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetStrategyClass( c)
*====================================
* Return the strategy class of a given strategy alias
* Hookable.
*
	Function GetStrategyClass( tcService)
		If INTL_HOOK_TEST
			Return THIS.oHook.GetStrategyClass( @tcService)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetTable()
*====================================
* Return the table for this object
* Hookable.
*
	Function GetTable()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetTable()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetUpdateMode()
*====================================
* Return the current update mode setting
* Hookable.
*
	Function GetUpdateMode()
		If INTL_HOOK_TEST
			Return THIS.oHook.GetUpdateMode()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::I()
*====================================
* Localize the passed object
* Hookable.
*
	Function I( txpara1, tcSpecialProc)
		If INTL_HOOK_TEST
			Return THIS.oHook.I( @txpara1, @tcSpecialProc)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::Init()
*====================================
*
	Function Init( txpara1, txPara2, txPara3)

*====================================
*-- cINTLAbstract::IsValidLanguage()
*====================================
* Hookable.
*
	Function IsValidLanguage( tcLanguage)
		If INTL_HOOK_TEST
			Return THIS.oHook.IsValidLanguage( @tcLanguage)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::IsInResource(x)
*====================================
* Hookable.
*
	Function IsInResource( txElement)
		If INTL_HOOK_TEST
			Return THIS.oHook.IsInResource( txElement)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::LoadStrategies()
*====================================
* Not Hooked
*
	Function LoadStrategies()
		Return .NULL.

*====================================
*-- cINTLAbstract::Localize( xx)
*====================================
	Function Localize( txpara1, txPara2)
		If INTL_HOOK_TEST
			Return THIS.oHook.Localize( @txpara1, @txPara2)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::LoopOut( o)
*====================================
*
	Function LoopOut( toPara1)
		If INTL_HOOK_TEST
			Return THIS.oHook.LoopOut( @toPara1)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::Mov( on)
*====================================
* Not Hooked
*
	Function Mov( toPassed, tnStackLevel)
		Return .NULL.

*====================================
*-- cINTLAbstract::objArray( oa)
*====================================
* Not Hooked: Traverses an object hierarchy
*   and fills a passed array with object references.
*
	Function objArray( toPassedObject, taPassedArray)
		Return .NULL.

*====================================
*-- cINTLAbstract::OpenStrategy( cc)
*====================================
* Open a particular strategy
* Hookable.
*
	Function OpenStrategy( tcFile, tcOptions)
		If INTL_HOOK_TEST
			Return THIS.oHook.OpenStrategy( @tcFile, @tcOptions)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::Pitch()
*====================================
* Not Hooked
*
	Function Pitch()
		Return .NULL.

*====================================
*-- cINTLAbstract::Pop()
*====================================
* Not Hooked
*
	Function Pop( toPassed)
		Return .NULL.

*====================================
*-- cINTLAbstract::Push()
*====================================
* Not Hooked
*
	Function Push( toPassed)
		Return .NULL.

*====================================
*-- cINTLAbstract::QueryInterface()
*====================================
* Not Hooked
*
	Function QueryInterface( IID, oInterface)
		Return .NULL.

*====================================
*-- cINTLAbstract::Release()
*====================================
* Not Hooked
*
	Function Release()
		Release THIS

*====================================
*-- cINTLAbstract::ResourceInsert( x)
*====================================
* Hookable.
*
	Function ResourceInsert( txPassed)
		If INTL_HOOK_TEST
			Return THIS.oHook.ResourceInsert( @txPassed)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetAlias( c)
*====================================
* Hookable.
*
	Function SetAlias( tcAlias)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetAlias( @tcAlias)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetConfig( x)
*====================================
* Hookable.
*
	Function SetConfig( txpara1)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetConfig( @txpara1)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetConversion( cnx)
*====================================
* Hookable.
*
	Function SetConversion( tcLocale, tnFactor, txOther)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetConversion( @tcLocale, @tnFactor, @txOther)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetDefaults()
*====================================
* Hookable.
*
	Function SetDefaults()
		If INTL_HOOK_TEST
			Return THIS.oHook.SetDefaults()
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetExplicit( l)
*====================================
* Hookable.
*
	Function SetExplicit( tlSetting)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetExplicit( @tlSetting)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetLanguage( cc)
*====================================
* Hookable.
*
	Function SetLanguage( tcLanguage, txPassed1)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetLanguage( @tcLanguage, @txPassed1)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetLocale( c)
*====================================
* Hookable.
*
	Function SetLocale( tcLocale)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetLocale( @tcLocale)
		Else
			Return .NULL.
		Endif


*====================================
*-- cINTLAbstract::SetHook( x)
*====================================
* Hookable.
*
	Function SetHook( txPassed)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetHook( @txPassed)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetRightToLeft( l)
*====================================
* Hookable.
*
	Function SetRightToLeft( tlSetting)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetRightToLeft( @tlSetting)
		Else
			Return .NULL.
		Endif


*====================================
*-- cINTLAbstract::SetStrategy( cx)
*====================================
* Hookable.
*
	Function SetStrategy( tcService, txClass)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetStrategy( @tcService, @txClass)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetStrategyClass( cc)
*====================================
* Hookable.
*
	Function SetStrategy( tcService, tcClass)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetStrategyClass( @tcService, @tcClass)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetTable( c)
*====================================
* Hookable.
*
	Function SetTable( tcFile)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetTable( @tcFile)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::SetUpdateMode( l)
*====================================
* Hookable.
*
	Function SetUpdateMode( tlTurnOn)
		If INTL_HOOK_TEST
			Return THIS.oHook.SetUpdateMode( @tlTurnOn)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLAbstract::GetVersion( x)
*====================================
* NotHookable.
*
	Function GetVersion( txPassed)
* RETURN ccProgramName+ CHR(13)+ CHR(10)+ THIS.cMajorVersion+"."+ THIS.cRevision+"."+ THIS.cBuild+ " "+ THIS.cDate
		Return ccProgramName+ " "+THIS.cMajorVersion+"."+ THIS.cRevision+"."+ THIS.cBuild+ " "+ THIS.cDate

*====================================
*-- cINTLAbstract::UpdateResource( xx)
*====================================
* Hookable.
*
	Function UpdateResource( txPassed, txLocation)
		If INTL_HOOK_TEST
			Return THIS.oHook.UpdateResource( @txPassed, @txLocation)
		Else
			Return .NULL.
		Endif

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L M e m e n t o
* Purpose..: This class serves as the parent class for most INTL classes and,
*            among other things, accesses protected properties.
* Version..: March 25 1996
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLMemento AS cINTLAbstract

*-- Exposed Properties
	cLang                = .NULL.
	cLocale              = .NULL.
	Name                 = "cINTLMemento"
	oCurrencyStrategy    = .NULL.
	oDataStrategy        = .NULL.
	oFontStrategy        = .NULL.
	oHook                = .NULL.
	oPictureStrategy     = .NULL.
	oStringStrategy      = .NULL.
	oRightToLeftStrategy = .NULL.

	Dimension Languages[1]
	Languages[1]=.NULL.

	Dimension aStrategies[ 1, 2]
	aStrategies[ 1]= .NULL.

*-- Protected Properties
* PROTECTED ARRAY laStack[ 1, MEMENTO_ELEMENTS]
	Dimension laStack[ 1, MEMENTO_ELEMENTS]
	laStack[ 1] = .NULL.

	Protected ;
		cCurrencyStrategy   , ;
		cDataStrategy       , ;
		cFontStrategy       , ;
		cLang               , ;
		cLocale             , ;
		cStringStrategy     , ;
		cRightToLeftStrategy, ;
		cType               , ;
		lExplicit           , ;
		lRightToLeft        , ;
		nDefaultConfig

	cType            = "Memento"
	nConfig          = .NULL.

*-- Connaisance alert: In this problem domain, there
*-- are many elements that one can reasonably expect.
*-- Here they are, references stored in domain-specific
*-- properties, there for the asking.
	cCurrencyStrategy   = .NULL.
	cDataStrategy       = .NULL.
	cFontStrategy       = .NULL.
	cLang               = .NULL.
	cLocale             = .NULL.
	cStringStrategy     = .NULL.
	cRightToLeftStrategy= .NULL.
	lExplicit           = .NULL.
	lRightToLeft        = .NULL.
	nDefaultConfig      = .NULL.


*====================================
*-- cINTLMemento::Init( [ o])
*====================================
*
	Function Init( toPrototype, txPassed2, txPassed3)
		If THIS.IsINTLClass( toPrototype)
*-- Grab properties from the prototype
			toPrototype.Mov( THIS)
		Else
*-- Configure properties to default values
			This.SetDefaults()
		Endif

*====================================
*-- cINTLMemento::aStrat( an)
*====================================
* This function, like all VFP "a" finctions,
* loads an array, in this case an array of
* supported localization strategies.
*
*  n=0: Standard 1- D array of strategy names
*  n=1: 2- D array, strategy names and pointers
*  n=2: 2- D array, strategy names and config integers
*

	Function aStrat( taArray, tnArrayType)
*-- Reject null parameters
		If ISNULL( taArray) OR ISNULL( tnArrayType)
			Return .NULL.
		Endif

		Local lnRetVal, lnI
		lnRetVal=0

		If TYPE( "taArray[ 1]")= "U"
			Return lnRetVal
		Endif

		If EMPTY( tnArrayType) OR ;
				TYPE( "tnArrayType")<> "N"

			tnArrayType=0
		Endif

		Do CASE
*-- Standard 1- D array of strategy names
		Case tnArrayType= 0
			For lnI=1 TO ALEN( THIS.aStrategies, 1)
				If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
					lnRetVal= lnRetVal+ 1
					Dimension taArray[ lnRetVal]
					taArray[ lnRetval]= THIS.aStrategies[ lnI, 1]
				Endif
			Endfor

*-- 2- D array, strategy names and pointers
		Case tnArrayType= 1
			For lnI=1 TO ALEN( THIS.aStrategies, 1)
				If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
					lnRetVal= lnRetVal+ 1
					Dimension taArray[ lnRetVal, 2]
					taArray[ lnRetval, 1]= THIS.aStrategies[ lnI, 1]
					taArray[ lnRetval, 2]= THIS.aStrategies[ lnI, 2]
				Endif
			Endfor

*-- 2- D array, strategy names and config integers
		Case tnArrayType= 2
			For lnI=1 TO ALEN( THIS.aStrategies, 1)
				lnRetVal= lnRetVal+ 1
				Dimension taArray[ lnRetVal, 2]
				taArray[ lnRetval, 1]= THIS.aStrategies[ lnI, 1]
				If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
					taArray[ lnRetval, 2]= THIS.aStrategies[ lnI, 2].GetConfig()
				Else
					taArray[ lnRetval, 2]= THIS.aStrategies[ lnI, 2]
				Endif
			Endfor

		Endcase

		Return lnRetVal

*====================================
*-- cINTLMemento::AdornMemento( [ o])
*====================================
* Puts an INTL cookie into the passed object...
*
	Function AdornMemento( oMementoHolder)

* ... if it can hold one.
		If TYPE( "oMementoHolder.BaseClass")<>"U" AND ;
				( oMementoHolder.Baseclass== "Form" OR ;
				oMementoHolder.Baseclass== "Page" OR ;
				oMementoHolder.Baseclass== "Toolbar" )


			If TYPE( "oMementoHolder.oINTLMemento")<> "O"
				oMementoHolder.AddObject( "oINTLMemento", "cINTLMemento")
			Else
*-- Make SURE it is of class INTL
				If ! THIS.IsINTLClass( oMementoHolder.oINTLMemento)
					oMementoHolder.oINTLMemento=CREATE( "cINTLMemento")
				Endif
			Endif

		Else

			Return .NULL.
		Endif

		This.Mov( oMementoHolder.oINTLMemento)

		Return oMementoHolder.oINTLMemento

*====================================
*-- cINTLMemento::GetConfig()
*====================================
* Return the configuration integer
*
	Function GetConfig()
		Return THIS.nConfig

*====================================
*-- cINTLMemento::GetExplicit()
*====================================
* Returns: The true if explicit localization mode
* is set.
*
	Function GetExplicit()
		Return THIS.lExplicit

*====================================
*-- cINTLMemento::GetLanguage()
*====================================
* Returns: String, the current language.
*
	Function GetLanguage()
		Return THIS.cLang

*====================================
*-- cINTLMemento::GetLocale()
*====================================
* Returns: String, the current locale.
*
	Function GetLocale()
		Return THIS.cLocale

*====================================
*-- cINTLMemento::GetRightToLeft()
*====================================
* Returns: The true if Right-To-Left writing is used
*
	Function GetRightToLeft()
		Return THIS.lRightToLeft

*====================================
*-- cINTLMemento::GetStrategy( c,n])
*====================================
* tcLocale: The Strategy- ID
* Returns:  Handle of the strategy
*           Handle or attribute (tnSpecial>0)
*
	Function GetStrategy( tcStrategy, tnSpecial)
		Local lcStrategy

		If EMPTY( tnSpecial)
			tnSpecial= 0
		Endif

*-- By default, return the string strategy
		If EMPTY( tcStrategy)
			lcStrategy= "String"
		Else
			lcStrategy= PROPER( STRTRAN( UPPER( tcStrategy), "CINTL"))
		Endif

*-- Assert.  Reject null parameters...
		If ISNULL( lcStrategy) OR ;
				TYPE( "lcStrategy")<> "C"

			Return .NULL.
		Endif

		tcStrategy= PROPER( lcStrategy)

		Local loRetVal, ;
			lnIndex

		loRetVal= .NULL.

		lnIndex= ASCAN( THIS.aStrategies, lcStrategy)

*-- If the INTL Oject doesn't exist. See if it can't be created
*-- and try again.
		If lnIndex=0
			This.SetStrategy( lcStrategy, THIS.QueryInterface( lcStrategy))
			lnIndex= ASCAN( THIS.aStrategies, lcStrategy)
		Endif

		If lnIndex<> 0 AND ;
				(THIS.IsINTLClass( THIS.aStrategies[ lnIndex+ 1]) OR ;
				tnSpecial>0)

			loRetVal= THIS.aStrategies[ lnIndex+ 1]
		Endif

		Return loRetVal

*====================================
*-- cINTLMemento::GetStrategyClass( cx)
*====================================
* Returns the name of the strategy class to
* be used for subsequent strategy object
* instantiations
*
	Function GetStrategyClass( tcAlias )
*-- Reject null parameter
		If ISNULL( tcAlias)
			Return .NULL.
		Endif

*--
		If EMPTY( tcAlias) OR ;
				TYPE( "tcAlias")<>"C"
			Return ""
		Endif

		Local llRetval, lcAlias
		lcRetVal= ""

		lcAlias= PROPER( tcAlias)


		If   lcAlias= "String" OR ;
				lcAlias= "Font" OR ;
				lcAlias= "Data" OR ;
				lcAlias= "Picture" OR ;
				lcAlias= "Currency" OR ;
				lcAlias= "Righttoleft"

			lcRetVal= THIS.c&lcAlias.Strategy

		Endif

		Return lcRetVal

*====================================
*-- cINTLMemento::Mov( [ o], n)
*====================================
* Move the operational properties of THIS object
* to the parameterized object.
*
	Function Mov( toPassTo, tnStackLevel)
*-- Reject null parameters
		If ISNULL( toPassTo) OR ISNULL( tnStackLevel)
			Return .NULL.
		Endif

		If ! THIS.IsINTLClass( toPassTo)
			toPassTo= THIS
		Endif

		If EMPTY( tnStackLevel)
			tnStackLevel=0
		Endif

		With toPassTo
			If tnStackLevel<> 0
				Local lnIndex
				lnIndex= MIN( tnStackLevel, ALEN( THIS.laStack, 1))
				.SetLanguage(    THIS.laStack[ lnIndex, 1])
				.SetConfig(      THIS.laStack[ lnIndex, 2])
				.SetExplicit(    THIS.laStack[ lnIndex, 3])
				.SetLocale(      THIS.laStack[ lnIndex, 4])
				.SetRightToLeft( THIS.laStack[ lnIndex, 5])
			Else
				.SetLanguage(    THIS.GetLanguage())
				.SetConfig(      THIS.GetConfig())
				.SetExplicit(    THIS.GetExplicit())
				.SetLocale(      THIS.GetLocale())
				.SetRightToLeft( THIS.GetRightToLeft())
*-- recurse engines!
				Dimension laThis[1], laThat[1]
				Local lnThis, lnThat
				lnThis= THIS.aStrat( @laThis, 2)
				lnThat= .aStrat(     @laThat, 1)
				Local lnI, lnMatchnum
				For lnI= 1 TO lnThis
					lnMatchnum=ASCAN( laThat, laThis[ lnI, 1])
					If lnMatchnum>0 AND ALEN(laThat)>1
						laThat[ lnMatchNum+1].SetConfig(laThis[ lnI, 2])
					Else
						.SetStrategy(laThis[ lnI, 1], laThis[ lnI, 2])
					Endif
				Endfor
			Endif
		Endwith

		Return .T.

*====================================
*-- cINTLMemento::Push( [ o])
*====================================
*
	Function Push( toPassed)

*-- Reject a null parameter
		If ISNULL( toPassed)
			Return .NULL.
		Endif

		Local lnPropsIndex
		lnPropsIndex= 1

		If TYPE( "toPassed")<> "O"
			toPassed= THIS
		Endif

		If ! ISNULL[ THIS.laStack[ 1]]
			Dimension THIS.laStack[ ALEN( THIS.laStack, 1)+ 1, MEMENTO_ELEMENTS]
			lnPropsIndex= ALEN( THIS.laStack, 1)
		Endif

		With toPassed
			This.laStack[ lnPropsIndex, 1]= .GetLanguage()
			This.laStack[ lnPropsIndex, 2]= .GetConfig()
			This.laStack[ lnPropsIndex, 3]= .GetExplicit()
			This.laStack[ lnPropsIndex, 4]= .GetLocale()
			This.laStack[ lnPropsIndex, 5]= .GetRightToLeft()
		Endwith

		Return lnPropsIndex

*====================================
*-- cINTLMemento::Pop( [ o])
*====================================
*
	Function Pop( toPassed)

*-- Reject a null parameter
		If ISNULL( toPassed)
			Return .NULL.
		Endif

		Local llRetval, lNumPara
		lNumPara=PARAMETERS()

		Do CASE
		Case lNumPara= 0
			toPassed= THIS
			llRetval= .T.
		Case TYPE( "toPassed") = "O"
			llRetval= .T.
		Endcase

		If llRetval
			This.Mov( toPassed, ALEN( THIS.laStack, 1))
			This.Pitch()
		Endif

		Return llRetval

*====================================
*-- cINTLMemento::Pitch()
*====================================
*
	Function Pitch()
*-- Clear the last element in the stack
		Local lxRetVal
		Do CASE
		Case ALEN( THIS.laStack, 1) > 1
			Dimension THIS.laStack[ ALEN( THIS.laStack, 1)- 1, MEMENTO_ELEMENTS]
			lxRetVal= .T.
		Case !ISNULL( THIS.laStack[ 1])
			lxRetVal= .T.
			This.laStack[ 1]= .NULL.
		Endcase
		Return lxRetVal

*====================================
*-- cINTLMemento::Release()
*====================================
* Not Hooked
*
	Function Release()
*-- Tickle the logical parent
		Local loTemp
		loTemp= THIS.GetLogicalParent()

		If THIS.IsINTLClass( loTemp)
			loTemp.SetStrategy( THIS.GetType(), .NULL. )
		Endif

		cINTLAbstract::Release()

*====================================
*-- cINTLMemento::QueryInterface( xo)
*====================================
* IID: Interface Id expected
* PInterface: Reference to an object
* Returns: Nothing
*
	Function QueryInterface( IID, oInt)

*-- Reject a null parameter
		If ISNULL( IID)
			Return .NULL.
		Endif

		If PARAMETERS() < 2
			Return .NULL.
		Endif

		IID=PROPER( IID)
		oInt= .NULL.

		Do CASE
		Case IID= INTERFACE_UNKNOWN
			oInt= THIS

		Case IID= IID_MEMENTO
			oInt= CREATEOBJECT( "cINTLMemento", oInt)

		Case IID= IID_INTL
			oInt= CREATEOBJECT( "Intl", oInt)

		Case IID= IID_STRING_STRATEGY
			oInt= CREATEOBJECT( "cINTLString", oInt)

		Case IID= IID_Font
			oInt= CREATEOBJECT( "cINTLFont", oInt)

		Case IID= IID_CURRENCY_STRATEGY
			oInt= CREATEOBJECT( "cINTLCurrency", oInt)

		Case IID= IID_PICTURE_STRATEGY
			oInt= CREATEOBJECT( "cINTLPicture", oInt)

		Case IID= IID_DATA_STRATEGY
			oInt= CREATEOBJECT( "cINTLData", oInt)

		Case IID= IID_RIGHTTOLEFT_STRATEGY
			oInt= CREATEOBJECT( "cINTLRightToLeft", oInt)

		Endcase

*====================================
*-- INTLMemento::SetConfig( [ n])
*====================================
* Set the configuration integer.
*
	Function SetConfig( txpara1)

		Local lxRetVal
		lxRetVal= .F.

*-- Reject a null parameter
		If ISNULL( txpara1)
			Return .NULL.
		Endif

*-- Numeric only
		If ATC( TYPE( "txPara1"), "NYL" ) = 0
			Return lxRetVal
		Endif

		Do CASE
		Case EMPTY( txpara1)
			This.nConfig= 0
			This.LoadStrategies()
			lxRetVal= .T.

*-- Just accept the configuration
		Case TYPE( "TxPara1")= "N" AND txpara1 > 0
			This.nConfig= txpara1
			This.LoadStrategies()
			lxRetVal= .T.
		Endcase

		Return lxRetVal

*====================================
*-- cINTLMemento::SetDefaults()
*====================================
* Sets INTL memento properties to default values
*
	Function SetDefaults()

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.SetDefaults()
		Endif

		Local llRetval, llAllPass
		llRetval= .F.
		This.Push()
		llAllPass= .F.

		Local ARRAY laScratch[ MEMENTO_ELEMENTS]

		laScratch[ 1]= THIS.SetLocale( ccDefaultLocale)
		laScratch[ 2]= THIS.SetLanguage( ccDefaultLanguage)
		laScratch[ 3]= THIS.SetConfig( THIS.nDefaultConfig)
		laScratch[ 4]= THIS.SetExplicit( .F.)
		laScratch[ 5]= THIS.SetRightToLeft( clDefaultRightToLeft)

		If laScratch[ 1] AND laScratch[ 2] AND laScratch[ 3] AND laScratch[ 4] AND laScratch[ 5]
			llRetval= .T.
			This.Pitch()
		Else
			This.POP()
		Endif
		Return llRetval

*====================================
*-- cINTLMemento::SetStrategy( cx)
*====================================
* Activate Put a strategy in the array of loaded
*   Strategies.
* tcAlias:    A character strategy name
* txStrategy: Strategy Class name, or
*             existing engine reference, or
*             config integer
*
	Function SetStrategy( tcAlias, txStrategy)

*-- Reject a null parameter
		If ISNULL( tcAlias)
			Return .NULL.
		Endif

*-- Bail if tcAlias is emty
		If EMPTY( tcAlias) OR ;
				( ! TYPE( "tcAlias")= "C")
			Return .F.
		Endif

		Local llRetval, lnIndex, lnElementIndex, loElement2, llRemoveStrategy
		llRetval=.T.

		tcAlias= PROPER( tcAlias)
		llRemoveStrategy= ISNULL( txStrategy)

*-- Convert a class name to an object
		If TYPE( "txStrategy")="C"
			loElement2= CREATEOBJECT( txStrategy)
		Else
			loElement2= txStrategy
		Endif

*-- Is this strategy in the stack already?
		lnElementIndex= ASCAN( THIS.aStrategies, tcAlias)

		If !llRemoveStrategy
			If ! INLIST( TYPE( "txStrategy"), "C", "O", "N")
				Return .F.
			Endif

			If lnElementIndex=0
*-- Strategy does not exist.  Add it
*-- Artefact alert: aStrategies is born with aStrategies[ 1, 1]= .NULL.
				If ISNULL( THIS.aStrategies[ 1]) OR TYPE( "THIS.aStrategies[ 1]")= "L"
					lnIndex= 1
				Else
					Dimension THIS.aStrategies[ ALEN( THIS.aStrategies, 1)+ 1, 2]
					lnIndex=ALEN( THIS.aStrategies, 1)
				Endif

				This.aStrategies[ lnIndex, 1]= tcAlias

*-- Do we already have an object of the
*-- correct class in the permanent pointers?
				If THIS.IsINTLClass( THIS.o&tcAlias.Strategy) AND ;
						THIS.o&tcAlias.Strategy.Class= loElement2.Class

					This.aStrategies[ lnIndex, 2]= THIS.o&tcAlias.Strategy
				Else
					This.aStrategies[ lnIndex, 2]= loElement2
				Endif

			Else
*-- Strategy exists already.
				lnIndex= ( lnElementIndex+ 1) /2
*!*	       IF ! THIS.IsINTLClass( THIS.aStrategies[ lnIndex+ 1]) OR ;
*!*	          loElement2.Class <> THIS.aStrategies[ lnIndex+ 1].Class
				If ! THIS.IsINTLClass( THIS.aStrategies[ lnIndex, 2]) OR ;
						loElement2.Class <> THIS.aStrategies[ lnIndex, 2].Class

					This.aStrategies[ lnIndex, 2]= loElement2
				Endif
			Endif

			If TYPE( "THIS.o&tcAlias.Strategy")<>"U"
				This.o&tcAlias.Strategy= THIS.aStrategies[ lnIndex, 2]
			Endif

		Else
			If lnElementIndex > 0
				=ADEL( THIS.aStrategies, ( lnElementIndex+ 1)/ 2)
				Dimension THIS.aStrategies[ MAX( 1, ALEN( THIS.aStrategies, 1)- 1), 2]
				This.o&tcAlias.Strategy= .NULL.
			Endif
		Endif

*-- Now adjust the nConfig integer so that SetStrategy()
*-- does an automatic SetConfig() if Possible
		Local lnFinalconfig, lnI
		lnFinalconfig= 0
		For lnI= 1 TO ALEN( THIS.aStrategies, 1)
			Do CASE
			Case TYPE( "THIS.aStrategies[ lni,1]") <> "C" && Nothing loaded
			Case THIS.aStrategies[ lni,1]= "String"
				lnFinalconfig= BITSET( lnFinalconfig, 0)
			Case THIS.aStrategies[ lni,1]= "Font"
				lnFinalconfig= BITSET( lnFinalconfig, 1)
			Case THIS.aStrategies[ lni,1]= "Data"
				lnFinalconfig= BITSET( lnFinalconfig, 2)
			Case THIS.aStrategies[ lni,1]= "Picture"
				lnFinalconfig= BITSET( lnFinalconfig, 3)
			Case THIS.aStrategies[ lni,1]= "Currency"
				lnFinalconfig= BITSET( lnFinalconfig, 4)
			Case THIS.aStrategies[ lni,1]= "Righttoleft"
				lnFinalconfig= BITSET( lnFinalconfig, 5)

			Endcase
		Endfor
		This.nConfig= lnFinalconfig


		Return llRetval

*====================================
*-- cINTLMemento::SetStrategyClass( cx)
*====================================
* Change the strategy class for subsequent
* automatic loading
* tcClassType:  A character strategy name
* tcClassName:  Strategy Class name, or
*             existing engine reference, or
*             config integer
*
	Function SetStrategyClass( tcAlias, tcStrategy)
*-- Reject null parameters
		If ISNULL( tcAlias) OR ;
				ISNULL( tcStrategy)
			Return .NULL.
		Endif

*--
		If EMPTY( tcAlias) OR EMPTY( tcStrategy)
			Return .F.
		Endif

		Local llRetval, lcAlias
		llRetval=.T.

		lcAlias= PROPER( tcAlias)

		Do CASE
		Case TYPE( "lcAlias") <> "C" AND ;
				TYPE( "tcStrategy") <> "C"
			llRetval= .F.

		Case lcAlias= "String" OR ;
				lcAlias= "Font" OR ;
				lcAlias= "Data" OR ;
				lcAlias= "Picture" OR ;
				lcAlias= "Currency" OR ;
				lcAlias= "Righttoleft"

			This.c&lcAlias.Strategy= tcStrategy

		Otherwise
			llRetval= .F.
		Endcase

		Return llRetval

*====================================
*-- cINTLMemento::SetExplicit( l)
*====================================
* Set the Explicit mode.
*
	Function SetExplicit( tlSetting)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.SetExplicit( @tlSetting)
		Endif

*-- Broadcast next to all strategies
		Local lnI
		For lnI=1 TO ALEN( THIS.aStrategies, 1)
			If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
				This.aStrategies[ lnI, 2].SetExplicit( tlSetting)
			Endif
		Endfor

		If TYPE( "tlSetting")<> "L"
			Return .F.
		Endif
		This.lExplicit= tlSetting
		Return .T.

*====================================
*-- cINTLMemento::SetLanguage( cc)
*====================================
*
	Function SetLanguage( tcLanguage, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.SetLanguage( @tcLanguage, @txPassed2)
		Endif

*-- Broadcast the new language to all
*-- strategy engines.
		Local lnI
		For lnI=1 TO ALEN( THIS.aStrategies, 1)
			If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
				This.aStrategies[ lnI, 2].SetLanguage( tcLanguage)
			Endif
		Endfor

*-- Reject a null parameter
		If ISNULL( tcLanguage)
			Return .NULL.
		Endif

		If ! TYPE( "tcLanguage")= "C" OR ;
				EMPTY( tcLanguage)
			Return .F.
		Endif

		If ! THIS.IsValidLanguage( tcLanguage)
			Return .F.
		Endif

		tcLanguage= PROPER( tcLanguage)
		If tcLanguage = PROPER( ccMyLang)
			This.cLang= ccDefaultLanguage
		Else
			This.cLang= PROPER( tcLanguage)
		Endif

		Local lcAlias
		lcAlias= THIS.GetAlias()
		If !ISNULL( lcAlias) AND TYPE( "txPassed2")= "C" AND USED( lcAlias)
			Private jcOrder
			jcOrder  = "c"+ txPassed2
*-- Halt, make sure the tag exists
			If IsTag( jcOrder, lcAlias )
				Set ORDER TO TAG ( jcOrder) IN ( lcAlias)
			Endif
		Endif

		Return .T.

*====================================
*-- cINTLMemento::SetLocale( c)
*====================================
* tcLocale: String, the locale.
* Returns:  True if successful.
*
	Function SetLocale( tcLocale)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.SetLocale( @tcLocale)
		Endif

*-- Broadcast next to all strategies
		Local lnI
		For lnI=1 TO ALEN( THIS.aStrategies, 1)
			If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
				This.aStrategies[ lnI, 2].SetLocale( tcLocale)
			Endif
		Endfor

*-- Reject a null parameter
		If ISNULL( tcLocale)
			Return .NULL.
		Endif

		If EMPTY( tcLocale) OR ;
				TYPE( "tcLocale")<> "C"
			Return .F.
		Endif

		tcLocale= PROPER( tcLocale)
		If tcLocale= PROPER( ccMyLocale)
			This.cLocale= ccDefaultLocale
		Else
			This.cLocale= PROPER( tcLocale)
		Endif

		Return .T.

*====================================
*-- cINTLMemento::SetHook( o)
*====================================
*-- Mementos hook mementos
*
	Function SetHook( txPassed1)
*-- Defer first to hooks so the
*-- new hook can be chained.
		Local llRetval, ;
			lcOldError, ;
			lnErrorCode, ;
			lxOldRef

*-- Resolve parameters
		lxOldRef= THIS.oHook
		llRetval= .T.

		This.oHook= .NULL.
		lcOldError= ON( "Error")
		lnErrorCode= 0

		On ERROR lnErrorCode=ERROR()
		Do CASE
		Case ISNULL( txPassed1)
			llRetval=.NULL.

		Case TYPE( "txPassed1") = "O" AND ;
				TYPE( "txPassed1.oHook")<> "U"
			This.oHook= txPassed1

		Case TYPE( "txPassed1") = "C"
			This.oHook= CREATEOBJECT( txPassed1)

		Otherwise
			llRetval= .F.
		Endcase

		If THIS.IsINTLClass( THIS.oHook)
			With THIS.oHook
				.SetLogicalParent( THIS)
				.SetLocale(   THIS.GetLocale())
				.SetLanguage( THIS.GetLanguage())
				.SetExplicit( THIS.GetExplicit())
				.SetRightToLeft( THIS.GetRightToLeft())
			Endwith
		Endif

		If lnErrorCode<> 0
			llRetval= .F.
			This.oHook= lxOldRef
		Endif

		On ERROR &lcOldError

		Return llRetval

*====================================
*-- cINTLMemento::SetRightToLeft( l)
*====================================
* Set the right-to-left writing mode.
*
	Function SetRightToLeft( tlSetting)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.SetRightToLeft( @tlSetting)
		Endif

*-- Broadcast next to all strategies
		Local lnI
		For lnI=1 TO ALEN( THIS.aStrategies, 1)
			If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
				This.aStrategies[ lnI, 2].SetRightToLeft( tlSetting)
			Endif
		Endfor

		If TYPE( "tlSetting")<> "L"
			Return .F.
		Endif
		This.lRightToLeft= tlSetting
		Return .T.

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: I N T L
* Purpose..: This class is the template method for localization
* Version..: March 25 1996
* Notes....: Configuration integers:
*                [ 1] Strings  (Default)
*                [ 2] Fonts
*                [ 4] Data
*                [ 8] Images
*                [16] Currency
*//////////////////////////////////////////////////////////////////////////////
Define CLASS Intl AS cINTLMemento

*-- Exposed properties
	Name= "INTL"
	cCurrencyStrategy    = "cINTLCurrency"
	cDataStrategy        = "cINTLData"
	cFontStrategy        = "cINTLFont"
	cPictureStrategy     = "cINTLPicture"
	cStringStrategy      = "cINTLString"
	cRightToLeftStrategy = "cINTLRightToLeft"
	cType                = "INTL"
	nDefaultConfig       = 1
	Dimension Languages[1]
	Languages[1]=.NULL.


*====================================
*-- INTL::Execute( ax)
*====================================
*
	Function Execute( lxPassed, txPassed2)

*-- Null!  Yech.
		If ISNULL( lxPassed)
			Return .NULL.
		Endif

		Local lcTypePassed, lxRetVal
		lcTypePassed= TYPE( "lxPassed")
		lxRetVal= .NULL.

		Do CASE
*-- lxPassed is an array of objects
		Case lcTypePassed= "O" AND TYPE( "lxPassed[ 1]")= "O"
*-- Call on each active strategy and execute it.
			Local lnI
			For lnI=1 TO ALEN( THIS.aStrategies, 1)

				If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
					This.aStrategies[ lnI, 2].Execute( @lxPassed, txPassed2)
				Endif
			Endfor

*-- lxPassed is a single object:
		Case lcTypePassed= "O"
*-- Note: txPassed could be a container of
*-- objects.
			Local ARRAY laScratch[ 1024]
			This.objArray( lcTypePassed, @laScratch)
			If TYPE( "laScratch[ 1]")= "O"
*-- Call on each active Strategy...
				Local lnI
				For lnI=1 TO ALEN( THIS.aStrategies, 1)
					If THIS.IsINTLClass( THIS.aStrategies[ lnI, 2])
						This.aStrategies[ lnI, 2].Execute( @laScratch, txPassed2)
					Endif
				Endfor
			Endif

*-- Character:
		Case TYPE( "lxPassed")= "C"
			This.I( lxPassed)

*-- Currency:
		Case TYPE( "lxPassed")= "Y"
			Local loCStrat
			loCStrat=GetStrategy( "Currency")
			If THIS.IsINTLClass( loCStrat)
				loCStrat.I( lxPassed)
			Endif
		Endcase

		Return lxRetVal

*====================================
*-- INTL::I( x1, [x2])
*====================================
*
	Function I( txPassed1, txPassed2)

*-- Nulls.  Yech.
		If ISNULL( txPassed1) OR ISNULL( txPassed2)
			Return .NULL.
		Endif

		Local lcType, llIsArray, lxRetVal
		lcType= TYPE( "TxPassed1")
		llIsArray= TYPE( "txPassed[ 1]")<> "U"
		lxRetVal= ''

*-- Branch based on the type of the first
*-- parameter passed.
		Do CASE
*-- Case character, defer to the hook engines
		Case lcType= "C" AND THIS.IsINTLClass( THIS.oHook)
			lxRetVal= THIS.oHook.I( @txPassed1, @txPassed2)

*-- Case object, localize the object
		Case TYPE( "txPassed1") = "O"
			lxRetVal= THIS.Localize( txPassed1, txPassed2)

*-- Case numeric, invoke the currency engine.
		Case ( !ISNULL( THIS.GetStrategy( "Currency"))) AND ;
				TYPE( "txPassed1") = "N"

			Local loCStrat
			loCStrat= THIS.GetStrategy( "Currency")
			lxRetVal= IIF( ISNULL( loCStrat), ;
				txPassed1, ;
				loCStrat.I( txPassed1, txPassed2))

		Otherwise
			lxRetVal= txPassed1
		Endcase
		Return lxRetVal


*====================================
*-- INTL::Init( [ c|n|o], [ c|n|o], [ c|n|o])
*-- You can pass a ( C)- Language, a ( N)
*-- Config, and/or an ( O)- Object, in any
*-- sequence
*====================================
	Function Init( txpara1, txPara2, txPara3)
		Set TALK OFF
		Local ;
			llConfigDone, ;
			llLangDone, ;
			llObjectDone, ;
			tcLanguage, ;
			tnConfig, ;
			toLocalize

		cINTLMemento::INIT( txpara1, txPara2, txPara3)

		Store .F. TO llLangDone, ;
			llConfigDone, ;
			llObjectDone

		tcLanguage= ""
		tnConfig  = 1
		toLocalize= .NULL.

*-- Resolve the parameters
		Local lcPara1Type, lcPara3Type, lcPara3Type
		lcPara1Type= TYPE( "txPara1")
		lcPara2Type= TYPE( "txPara2")
		lcPara3Type= TYPE( "txPara3")

		Do CASE
		Case lcPara1Type="C"
			tcLanguage= PROPER( txpara1)
			llLangDone= .T.
		Case lcPara1Type="N"
			tnConfig= txpara1
			llConfigDone= .T.
		Case lcPara1Type="O"
			toLocalize= txpara1
			llObjectDone= .T.
		Endcase

		Do CASE
		Case lcPara2Type="C" AND ! llLangDone
			tcLanguage= PROPER( txPara2)
			llLangDone= .T.

		Case lcPara2Type="N" AND ! llConfigDone
			tnConfig= txPara2
			llConfigDone= .T.

		Case lcPara2Type="O" AND ! llObjectDone
			toLocalize= txPara2
			llObjectDone= .T.

		Endcase

		Do CASE
		Case lcPara3Type="C" AND ! llLangDone
			tcLanguage= PROPER( txPara3)

		Case lcPara3Type="N" AND ! llConfigDone
			tnConfig= txPara3

		Case lcPara3Type="O" AND ! llObjectDone
			toLocalize= txPara3

		Endcase

*-- Set the language member
		If ! THIS.SetLanguage( IIF( EMPTY( tcLanguage), ;
				ccDefaultLanguage, ;
				tcLanguage))
*-- This is legit.  When all fails, default.
			This.SetLanguage( ccDefaultLanguage)
		Endif

*-- Load a string strategy object reference into this
*-- special property to handle some default behavior
		This.oStringStrategy=THIS.GetStrategy( "String")

*-- Configure this object.
		This.SetConfig( tnConfig)
		This.SetHook( THIS.oStringStrategy)

*-- Localize upon instantiation?
		Local lcLanguage, lcLocale
		lcLanguage= THIS.GetLanguage()
		lcLocale=THIS.GetLocale()
		If PROPER( lcLanguage)<> ccDefaultLanguage OR ;
				PROPER( lcLocale) <> ccDefaultLocale

			If ISNULL( toLocalize)
				This.Localize( lcLanguage)
			Else
				This.Localize( lcLanguage, toLocalize)
			Endif

		Endif
	Endfunc

*====================================
*-- INTL::GetConversion(xxx)
*====================================
*
	Function GetConversion( tcLocale, txOther1, txOther2)
*-- A hook call, basically
		Local lxtest
		lxtest= cINTLMemento::GetConversion( @tcLocale, @txOther1, @txOther2)
		If !ISNULL( lxtest)
			Return lxtest
		Else
*-- See if there is a currency strategy
			lxtest= THIS.GetStrategy( "Currency")
			If THIS.IsINTLClass( lxtest)
				Return lxtest.GetConversion( @tcLocale, @txOther1, @txOther2)
			Else
				Return .NULL.
			Endif
		Endif

*====================================
*-- INTL::LoadLanguageCollection()
*====================================
*
	Function LoadLanguageCollection( toPassed)
		Local ARRAY laLanguages[ 1]
		Local lnLangs, lnI
		If ! THIS.IsINTLClass( toPassed)
			toPassed= THIS
		Endif
		lnLangs= toPassed.aLang( @laLanguages)
		If lnLangs>0
			Dimension toPassed.Languages[ lnLangs]
			For lnI= 1 TO lnLangs
				toPassed.Languages[ lnI]= laLanguages[ lnI]
			Endfor
		Else
			Dimension toPassed.Languages[ 1]
			toPassed.Languages[ 1]= .NULL.
		Endif
		Return lnLangs

*====================================
*-- INTL::LoadStrategies()
*====================================
*
	Function LoadStrategies()

*-- Broadcast first to any hook
		If INTL_HOOK_TEST
			This.oHook.LoadStrategies()
		Endif

		Local lnThisConfig
		lnThisConfig= THIS.GetConfig()
		If ISNULL( lnThisConfig)
			Return .F.
		Endif

		This.oStringStrategy= CREATE( THIS.cStringStrategy)

		If BITTEST( lnThisConfig, 0)
			This.SetStrategy( "String",  THIS.oStringStrategy)
			Local oX
			oX= THIS.GetStrategy( "String")
			If THIS.IsINTLClass( oX)
				oX.SetLocale( THIS.GetLocale())
				oX.SetLanguage( THIS.GetLanguage())
				oX.SetExplicit( THIS.GetExplicit())
				oX.SetRightToLeft( THIS.GetRightToLeft())

			Endif

*-- Config the hook also
			This.SetHook( .NULL.)
			This.SetHook( oX)

		Else
			This.SetStrategy( "String", .NULL.)
*-- kill the hook also
			If THIS.IsINTLClass( THIS.GetHook())
				This.SetHook( .NULL.)
			Endif
		Endif

		If BITTEST( lnThisConfig, 1)
			This.SetStrategy( "Font", THIS.cFontStrategy )
		Else
			This.SetStrategy( "Font", .NULL.)
		Endif

		If BITTEST( lnThisConfig, 2)
			This.SetStrategy( "Data", THIS.cDataStrategy )
		Else
			This.SetStrategy( "Data", .NULL.)
		Endif

		If BITTEST( lnThisConfig, 3)
			This.SetStrategy( "Picture", THIS.cPictureStrategy )
		Else
			This.SetStrategy( "Picture", .NULL.)
		Endif

		If BITTEST( lnThisConfig, 4)
			This.SetStrategy( "Currency", THIS.cCurrencyStrategy )
			Local oX
			oX= THIS.GetStrategy( "Currency")
			oX.SetLocale( THIS.GetLocale())
		Else
			This.SetStrategy( "Currency", .NULL.)
		Endif

		If BITTEST( lnThisConfig, 5)
			This.SetStrategy( "RightToLeft", THIS.cRightToLeftStrategy )
		Else
			This.SetStrategy( "RightToLeft", .NULL.)
		Endif

		Return .T.

*====================================
*-- INTL::Localize( [ c|o[ o|c]])
*====================================
*-- You can pas a ( C)- language/locale and
*-- an ( O)- Object in any sequence.
*? ER: Accept an array of objects
*-- Returns: The previous locale identifier

	Function Localize( txpara1, txPara2)

*-- Nulls.  Done.
		If ISNULL( txpara1) OR ISNULL( txPara2)
			Return .NULL.
		Endif

		Local lcRetVal, ;
			llOldLockScreen, ;
			loBasis, ;
			loScreenLockedObj, ;
			tcLanguage, ;
			toParent

		loScreenLockedObj= .NULL.
		lcRetVal= THIS.GetLanguage()

*-- Resolve passed objects
*-- If the first parameter is an object...
		If TYPE( "txPara1")= "O"
*-- ...assume, for now, that the object passed is the
*-- parent of a collection of objects to be localized.
			toParent= txpara1

*-- Resolve the language which may, in this case, be
*-- passed as the second parameter.
			If TYPE( "txpara2")= "C"
				tcLanguage= PROPER( txPara2)
			Else
				tcLanguage= THIS.GetLanguage()
			Endif
		Endif

*-- If we don't have a collection of objects to localize yet...
		If TYPE( "toParent")<> "O"
*-- ...is this INTL object a member of a container?  If
*-- so then we'll take that container as the basis for
*-- the collection of objects to localize...
			If TYPE( "THIS.Parent")= "O"
				loBasis= THIS.Parent
			Else
				loBasis= THIS
			Endif
		Else
*-- ... otherwise the basis for the localization is the
*-- collection we've previously identified.
			loBasis= toParent
		Endif

*-- Resolve Passed Languages
		Do CASE
*-- 1) No language thus far.
		Case EMPTY( tcLanguage)
			tcLanguage= THIS.GetLanguage()
*-- 2) Language matches the original language.
		Case UPPER( tcLanguage)== UPPER( ccMyLang)
			tcLanguage= ccDefaultLanguage
		Endcase

*-- What locale are we in?
		tcLocale= THIS.GetLocale()

*-- Step 1.  Freeze the display
*-- Not all objects are in forms, and
*-- Toolbars don't have a Lockscreen property...
		Do CASE
		Case loBasis.BaseClass=="Form"
			loScreenLockedObj= loBasis
			llOldLockScreen  = loScreenLockedObj.Lockscreen
			loScreenLockedObj.LockScreen=.T.

		Case TYPE( "THISFORM")="O" AND ;
				NORM( THISFORM.Baseclass)<> NORM( "Toolbar")

			loScreenLockedObj= THISFORM
			llOldLockScreen  = THISFORM.Lockscreen
			Thisform.Lockscreen= .T.
		Endcase

*-- Step 2.  Save the current agent's config, assume a default cookie
		Local ;
			lcCookieLanguage, ;
			lcCookieLocale, ;
			lcFinalLanguage, ;
			lcFinalLocale, ;
			llCookieHere, ;
			lnCookieConfig, ;
			lnFinalconfig

		lcCookieLanguage= ccDefaultLanguage
		lcCookieLocale  = ccDefaultLocale
		lcFinalLocale   = tcLocale
		lcFinalLanguage = tcLanguage
		lnFinalconfig   = THIS.GetConfig()
		lnCookieConfig  = .NULL.

		This.SetLocale( lcFinalLocale)
		This.SetLanguage( lcFinalLanguage)

		This.Push()

*-- Step 3. Check for a cookie.
		If ( loBasis.Baseclass== "Form" OR ;
				loBasis.Baseclass== "Page" OR ;
				loBasis.Baseclass== "Toolbar") AND ;
				TYPE( "loBasis.oINTLMemento")="O" AND ;
				THIS.IsINTLClass(loBasis.oINTLMemento)

			llCookieHere= .T.

*-- Step 3a.  Use the cookie to configure THIS
			lcCookieLocale  = loBasis.oINTLMemento.GetLocale()
			lcCookieLanguage= loBasis.oINTLMemento.GetLanguage()
			lnCookieConfig  = loBasis.oINTLMemento.GetConfig()
			lnFinalconfig   = BITOR( lnFinalconfig, lnCookieConfig)
			loBasis.oINTLMemento.Mov( THIS)
		Endif


*-- Step 4.  Collection access being so slow, load an array with object pointers.
		Dimension laObjects[ 1]
		=THIS.objArray( loBasis, @laObjects)

*-- Step 5.  Localize back to cOriginal, if required
		If llCookieHere AND ( ;
				lcCookieLanguage<> ccDefaultLanguage OR ;
				lcCookieLocale <> ccDefaultLocale OR ;
				lnFinalconfig <> THIS.GetConfig() )

			If lcCookieLocale <> ccDefaultLocale
				This.SetLocale( ccDefaultLocale)
			Endif

			If lcCookieLanguage<> ccDefaultLanguage
				This.SetLanguage( ccDefaultLanguage, lcCookieLanguage)
			Endif

			This.Execute( @laObjects, -1)
		Endif


*-- Step 6.  Localize to the new language/locale (if required)
		This.POP()
		This.SetConfig( lnFinalconfig)

		If lcFinalLanguage<> ccDefaultLanguage OR ;
				lcFinalLocale<> ccDefaultLocale OR ;
				lnFinalconfig <> lnCookieConfig

			This.SetLanguage( lcFinalLanguage, ccDefaultLanguage)
			This.Execute( @laObjects, +1)

*-- Leave a cookie behind
			This.AdornMemento( loBasis)

		Else

*-- Remove the cookie
			If TYPE( "loBasis.oINTLMemento")= "O"
				loBasis.RemoveObject("oINTLMemento")
			Endif
		Endif


*-- Unlock the screen
		If ! ISNULL( loScreenLockedObj)
			loScreenLockedObj.Lockscreen= llOldLockScreen
		Endif

		Return lcRetVal

*====================================
*-- INTL::ObjArray( oa)
*====================================
* Sample call:
*   DIMENSION laTempArray[ 1]
*   =ACOPY( THIS.laElements, laTempArray)
*   =objArray( THIS.loMasterContainer, @laTempArray)
*   =ACOPY( laTempArray, THIS.laElements )
*
	Function objArray( toPassedObject, taPassedArray)

		If ISNULL( toPassedObject) OR ISNULL( taPassedArray)
			Return .NULL.
		Endif

		Local lnI, laSelObj, lcObject, laTempArray, lcbaseClass, loIterator
		loIterator= .NULL.

		If TYPE( "toPassedObject")<> "O" OR TYPE( "taPassedArray[ 1]")= "U"
			Return 0
		Endif

		Dimension laSelObj[ 1]
		lcbaseClass= UPPER( toPassedObject.BaseClass)+ " "

*-- Don't bother with ignorables.
		If !( lcbaseClass $ ccIgnoreables)
			Dimension taPassedArray[ IIF( ALEN( taPassedArray)=1 AND ;
TYPE( "taPassedArray[ 1]")<> "o", ;
1, ;
ALEN( taPassedArray)+ 1)]

			taPassedArray[ ALEN( taPassedArray)]= toPassedObject
		Endif

		If lcbaseClass $ ccContainers AND ( AMEMBERS( laSelObj,toPassedObject,2)>0)
			loIterator= CREATE( "cINTLTraverse", toPassedObject)
			Local oObjectAdd
			oObjectAdd= .F.
			Do WHILE !ISNULL( oObjectAdd)
				oObjectAdd= loIterator.Next()
				If !ISNULL( oObjectAdd)
					Dimension taPassedArray[ ALEN( taPassedArray)+ 1 ]
					taPassedArray[ ALEN( taPassedArray)]= oObjectAdd
				Endif
			Enddo
		Endif
		Return

*====================================
*-- INTL::SetConversion(cn[x])
*====================================
*
	Function SetConversion(tcLocale, tnFactor, txOther)
		Local lxtest
*-- A hook call, basically
		lxtest= cINTLMemento::SetConversion( @tcLocale, @tnFactor, @txOther)
		If !ISNULL( lxtest)
			Return lxtest
		Else
*-- See if there is a currency strategy
			lxtest= THIS.GetStrategy( "Currency")
			If THIS.IsINTLClass( lxtest)
				Return lxtest.SetConversion( @tcLocale, @tnFactor, @txOther)
			Else
				Return .NULL.
			Endif
		Endif

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L S T R A T E G Y
* Purpose..: SuperClass for localization classes
* Version..: March 25 1996
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLStrategy AS cINTLMemento

	Protected cAlias,  ;
		cTable,  ;
		lStrategyOpen, ;
		lUpdate, ;
		lUpdateable

	cAlias         = .NULL.
	cTable         = .NULL.
	lStrategyOpen  = .F.
	Lupdate        = .T.
	lUpdateable    = .T.
	nDefaultConfig = 1
	cType          = "Strategy"

*====================================
*-- cINTLStrategy::GetAlias()
*====================================
* Returns the alias name of the strategy's
* resource table.
*
	Function GetAlias()
		Return THIS.cAlias

*====================================
*-- cINTLStrategy::GetTable()
*====================================
* Returns the name of the strategy's
* resource table.
*
	Function GetTable()
		Return THIS.cTable


*====================================
*-- cINTLStrategy::GetUpdateMode()
*====================================
* Returns the setting for the update mode
* of the current strategy.
*
	Function GetUpdateMode()
		Return THIS.lUpdate

*====================================
*-- cINTLStrategy::I( txpara1, tcSpecialProc)
*====================================
	Function I( txpara1, tcSpecialProc)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.I( @txpara1, @tcSpecialProc)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject null parameters
		If ISNULL( txpara1) OR ISNULL( tcSpecialProc)
			Return .NULL.
		Endif

		Local ;
			jcOldExact, ;
			jcPossible, ;
			jcRetVal, ;
			jcSearchString, ;
			jcStringsFile, ;
			jlHadC_Enter, ;
			jlHadEsc, ;
			jlHadHotKey, ;
			jnNewCol, ;
			jnNumPara, ;
			jnParaLen, ;
			jnParaLPad, ;
			jnParaRPad, ;
			JnRatio

		jnNumPara = PARAMETERS()

		Do CASE
*-- Nothing to process. Done.
		Case EMPTY( txpara1) OR ISNULL( txpara1)
			Return txpara1

*-- Non Character. Done.
		Case TYPE( "txPara1")<> "C"
			Return txpara1
		Endcase

		If jnNumPara= 1
			tcSpecialProc= ""
		Endif

*?  =============================================
*?  This whole test might not be necessary.  Removing or
*?  simplifying this will improve performance.
*?
		If ! THIS.lStrategyOpen
			If ! THIS.OpenStrategy()
*-- Nothing can be done...
				Return txpara1
			Else
				This.lStrategyOpen=.T.
			Endif
		Endif
*?
*?  =============================================

*-- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*-- Lets remember a few things about our phrase
*-- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		jnParaLen    = LENC( txpara1)

*-- Leading spaces
		jnParaLPad   = jnParaLen - LENC( LTRIM( txpara1))

*-- Trailing spaces
		jnParaRPad   = jnParaLen - LENC( RTRIM( txpara1))

*-- Remember if Hot keys are present
		If "\" $ txpara1
			jlHadEsc    = "\?" $ txpara1
			jlHadC_Enter= "\!" $ txpara1
			jlHadHotKey = "\<" $ txpara1
		Endif
		jlHadColon  = RIGHTC( txpara1, 1)= ":"
		jlHadEqual  = RIGHTC( txpara1, 1)= "="

*-- Note that NoHot() just returns a modified passed string.
*-- We ALLWAYS want this passed by
*-- value, so....
		jcSearchString = ALLTRIM( NoHot( txpara1))

*-- Exact must be ON
		jcOldExact = SET( "EXACT")
		Set EXACT ON

		If EMPTY( Order( "TradAppInt"))
			Local lcTagname
			lcTagname= "c"+ THIS.GetLanguage()
			If ! EMPTY( lcTagname)
				Set ORDER TO ( lcTagname) IN ("TradAppInt")
			Else
*-- Thanks to Rick Hodder for this one...
				Set EXACT &jcOldExact
				Return txpara1
			Endif
		Endif

		If SEEK(  jcSearchString, "TradAppInt")
			Local cLang
			cLang=THIS.GetLanguage()

			If ISNULL( cLang)
				cLang=ccDefaultLanguage
			Endif
			jcPossible = TRIM( "TradAppInt"+'.c'+cLang)
		Else
			jcPossible = ""
		Endif

*-- Sorry to be slow...
		Set EXACT &jcOldExact

*?  =============================================
*?  This feature might not be necessary.  Removing this
*?  can increase speed.  You might not want to have this
*?  segment in a production version.  This adds the
*?  unfound string to the table for future translation
*?  Note the limitation - - no hot keys are conveyed
*?  by the special procs process ( jcSearchString)
		If ! FOUND( "TradAppInt") AND THIS.GetUpdateMode()
			If PROPER( ORDER( "TradAppInt"))== PROPER( ccDefaultLanguageField)
				This.ResourceInsert( IIF( EMPTY( tcSpecialProc), ;
					ALLTRIM( txpara1), ;
					jcSearchString))
			Endif
		Endif
*?  =============================================
		jcRetVal = ""

		If Empty( jcPossible)
			jcRetVal = txpara1
		Else

*-- Remove any hotkeys the object didn't have
			If !jlHadEsc
				jcPossible = STRTRAN( jcPossible, "\?")
			Else
*-- Thanks to Bob Grommes for the following
				If ! "\?" $ jcPossible
					jcPossible = "\?" + jcPossible
				Endif
			Endif

			If !jlHadC_Enter
				jcPossible = STRTRAN( jcPossible, "\!")
			Else
*-- Thanks to Bob Grommes for the following
				If ! "\!" $ jcPossible
					jcPossible = "\!" + jcPossible
				Endif
			Endif

			If !jlHadHotKey
				jcPossible = STRTRAN( jcPossible, "\<")
			Endif

			If !jlHadColon AND RIGHTC( jcPossible, 1)= ":"
				jcPossible = LEFTC( jcPossible, LENC( jcPossible)- 1)
			Endif

			If !jlHadEqual AND RIGHTC( jcPossible, 1)= "="
				jcPossible = LEFTC( jcPossible, LENC( jcPossible)- 1)
			Endif

*-- Restore leading and trailing spaces
			jcRetVal =  REPLICATE( " ", jnParaLPad)+ jcPossible+ ;
				REPLICATE( " ", jnParaRPad)

		Endif

		Return jcRetVal


*====================================
*-- cINTLStrategy::Init( toPassed)
*====================================
* Ignore this object?
	Function Init( toPassed)

		cINTLMemento::Init( toPassed)

*-- Open resources, if required.
		Local lcTable
		lcTable= THIS.GetTable()
		If ( !ISNULL( lcTable)) AND ;
				( !EMPTY( lcTable)) AND ;
				( !USED( lcTable)) AND ;
				( !THIS.OpenStrategy())

*? Raise an exception?
			Return .F.
		Endif

*====================================
*-- cINTLStrategy::LoopOut( toPassed)
*====================================
* Ignore this object?
*
	Function LoopOut( toPassed)

		Local llRetval
		llRetval= .F.

*-- Comment field ignore
*-- Columns and headers have no comment property!!!  Argh!
*? Having to do the following is expensive and, in my opinion,
*? stupid. This test must fire for every object.  Sheesh!
*? Removing this IF statement is can improve performance
*? if you don't intend to use INTL IGNORE in comment fields.
		If !toPassed.BaseClass $ "Column Header Separator" AND ;
				"INTL IGNORE" $ UPPER(toPassed.Comment)
			Return .T.
		Endif

*-- INTL Property ignore
		If TYPE( "toPassed.INTL") <> "U"

			lxObjINTL= toPassed.Intl

*-- IF INTL property is NULL, do as usual <<- - TAKE NOTE!
			If ! ISNULL( lxObjINTL)
*-- Type?
				Do CASE
*-- It's an object
				Case THIS.IsINTLClass( lxObjINTL)
					lxObjINTL.Localize( toPassed)
					Return .T.

				Case TYPE( "lxObjINTL")="N"
*-- zero, or less, means ignore
					If lxObjINTL<= 0
						Return .T.
					Else
*-- Greater than zero, and different from current,
*-- means create a temporary new INTL object to
*-- handle the localize request
						If lxObjINTL<>THIS.GetConfig()
							Local loTempINTL
							loTempINTL= CREATE("INTL")
*-- Configure the temp INTL object
							This.Mov( loTempINTL)                 && New
*-- Modify config of temp INTL object
							loTempINTL.SetConfig( toPassed.Intl)  && New
							loTempINTL.Localize( toPassed)
							Return .T.
						Endif
					Endif

*-- INTL=False value means ignore
				Case TYPE( "lxObjINTL")="L" AND !lxObjINTL
					Return .T.
				Endcase
			Endif
		Else
			If THIS.GetExplicit()
				Return .T.
			Endif
		Endif
		Return llRetval

*====================================
*-- cINTLStrategy::OpenStrategy( [ c[ c]])
*====================================
*
	Function OpenStrategy( tcFile, tcOptions)

*-- Nulls. Sorry.
		If ISNULL( tcFile) OR ISNULL( tcOptions)
			Return .NULL.
		Endif

		Local llRetval, lSetIndex, lSetExclusive, lcAlias
		llRetval= .F.

		lcAlias=THIS.GetAlias()

		If EMPTY( tcFile)
			tcFile= THIS.GetTable()
		Endif

		If EMPTY( tcFile) OR ! THIS.SetTable( tcFile)
			Return llRetval
		Endif

		If EMPTY( tcOptions)
			tcOptions=""
		Else
			tcOptions=UPPER( tcOptions)
		Endif

		lSetIndex     = ! ( "NOINDEX" $ tcOptions)
		lSetExclusive = "EXCLUSIVE" $ tcOptions

		If ! USED( lcAlias)
			If ! FILE( tcFile)
				tcFile = GETFILE( "DBF", ;
					"Where is "+ lcAlias+ " table?", ;
					"Open", ;
					1)

				If "Untitled" $ tcFile
*-- Remove the path from the file name
* tcFile=THIS.TrimFile( tcFile)+ lcAlias+ ".DBF"
					tcFile= ALLTRIM( IIF( RATC( "\", tcFile)=0, ;
						tcFile, ;
						LEFTC( tcFile, RATC( "\", tcFile))))+ ;
						lcAlias+ ".DBF"

				Endif

				If ! ".DBF" $ UPPER( tcFile) OR ;
						! FILE( tcFile)
					=THIS.CreateStrategyTable( tcFile)
				Endif
			Endif

*-- Error block start
			Local llError, lcOldError
			lcOldError= ON( "ERROR")
			On ERROR llError= .T.

			If ! lSetExclusive
				Use ( tcFile) IN 0 ALIAS &lcAlias ORDER TAG (ccDefaultLanguageField) AGAIN SHARED
			Else
				Use ( tcFile) IN 0 ALIAS &lcAlias ORDER TAG (ccDefaultLanguageField) EXCLUSIVE
			Endif

			On ERROR &lcOldError

			If llError
*? raise an exception?
				Return .F.
			Endif
*-- Error block End


			If lSetIndex
*-- Check if the tag exists!
				If TAGCOUNT( "TradAppInt", "TradAppInt") = 0
					This.CreateStrategyCDX()
				Endif
				If EMPTY( ORDER())
					Set ORDER TO TAG (ccDefaultLanguageField) IN &lcAlias
				Endif
			Endif
		Else
			If lSetExclusive
				Select ("TradAppInt")
				Use ( DBF()) ALIAS &lcAlias EXCLUSIVE
			Endif

			If lSetIndex
*-- Make sure order is set
				If !IsTag( ccDefaultLanguageField, lcAlias)
					This.CreateStrategyCDX()
				Endif
			Endif
		Endif

*====================================
*-- cINTLStrategy::ResourceInsert( c[c])
*====================================
* Insert the passed item into the resource file
*
	Function ResourceInsert( txPassed, tcWhere)
		If ISNULL( txPassed)
			Return .NULL.
		Endif
		If ISNULL( tcWhere) OR EMPTY( tcWhere)
			tcWhere=""
		Endif

		Local lcAlias, lxTemp, llRetval
		lcAlias= THIS.cAlias
		lxTemp=lcAlias + "."+ccDefaultLanguageField
		lxTemp=&lxTemp

		If TYPE( "txPassed") = TYPE( "lxTemp")
			llRetval= .T.
			Insert INTO (THIS.cAlias) ;
				( (ccDefaultLanguageField)) ;
				VALUES (  txPassed               )
			This.ResourceLogLocation(  txPassed, tcWhere)
		Endif

*====================================
*-- cINTLStategy::ResourceLogLocation( c[c])
*====================================
* Update the cWhere field in the resource table
*
	Function ResourceLogLocation( tcPassed, tcWhere)
		If ISNULL( tcPassed)
			Return .NULL.
		Endif
		If TYPE( "tcPassed") <> "C" OR EMPTY( tcPassed)
			Return .F.
		Endif
		If TYPE( "tcWhere") <> "C"
			Return .F.
		Endif
		Local lcAlias, lxTemp, llRetval
		lcAlias= THIS.cAlias
		lxTemp=lcAlias + "."+ccDefaultLanguageField
		lxTemp=&lxTemp

		If TYPE( "tcPassed") = TYPE( "lxTemp")
			If TYPE( "&lcAlias..cWhere") <> "U"
				If SEEK( NoHot(tcPassed), THIS.cAlias, ccDefaultLanguageField)
					llRetval= .T.
					If ATC( tcWhere, &lcAlias..cWhere)= 0
						Local lnAlias
						lnAlias= SELECT()
						Select ( lcAlias)
						Replace cWhere WITH cWhere + ;
							IIF(EMPTY( cWhere),'',CHR(13)+ CHR(10))+ ;
							tcWhere
						Select (lnAlias)
					Endif
				Else
				Endif
			Else
				This.ResourceInsert( tcPassed, tcWhere)
			Endif
		Endif

*====================================
*-- cINTLStrategy::SetAlias( c)
*====================================
* Sets the alias of the table used by
* this INTL strategy
*
	Function SetAlias( tcAlias)
		If ISNULL( tcAlias)
			Return .NULL.
		Endif

		Local llRetval
		llRetval= .F.
		If ( ! EMPTY( tcAlias)) AND ;
				TYPE( "tcAlias") = "C"

			This.cAlias= tcAlias
			llRetval= .T.
		Endif
		Return llRetval


*====================================
*-- cINTLStrategy::SetTable( c)
*====================================
* Sets the table used by this INTL strategy
*
	Function SetTable( tcFile)
		If ISNULL( tcFile)
			Return .NULL.
		Endif

		Local llRetval
		llRetval= .F.
		If ( ! EMPTY( tcFile)) AND ;
				TYPE( "tcFile") = "C" AND ;
				FILE( tcFile)

			This.cTable= tcFile
			llRetval= .T.
		Endif
		Return llRetval


*====================================
*-- cINTLStrategy::SetUpdateMode( l)
*====================================
* tlTurnOn: Logical turn on?
* Returns:  True if successful.
*
	Function SetUpdateMode( tlTurnOn)

*-- Reject a null parameter
		If ISNULL( tlTurnOn)
			Return .NULL.
		Endif

*-- Bail if we aren't inherantly updateable
		If ! THIS.lUpdateable
			Return .F.
		Endif

*-- Cast numerics. Make 0, negatives=.F., .T. otherwise.
		If TYPE( "tlTurnOn")= "N"
			tlTurnOn= tlTurnOn > 0
		Endif

*-- Bail if parameter is bad
		If TYPE( "tlTurnOn")<> "L"
			Return .F.
		Endif
		This.lUpdate= tlTurnOn
		Return .T.
	Endfunc


Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L C U R R E N C Y
* Purpose..: Currency localization class
* Version..: March 25 1996
*
* Remarks..: This class is my standard (and minimalist) implementation for
*            localizing currency objects
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLCurrency AS cINTLStrategy
*-- Exposed properties
	Name = "cINTLCurrency"
	cType= "Currency"


	Dimension aConversion[ 1, 2]
	aConversion[ 1, 1]= ccDefaultLanguage
	aConversion[ 1, 2]= 1
	lUpdateable= .F.

*====================================
*-- INTLCurrency::Execute( ax)
*====================================
* Traverse an array of object references
*
	Function Execute( laObjects, txPassed2)

		#Define coINTL  "_SCREEN.oINTL"

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.Execute( @laObjects, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

		If ISNULL( laObjects)
			Return .NULL.
		Endif

		Local ;
			lcFontCombo,     ;
			lcObjBaseClass,  ;
			lnBreak,         ;
			lnConfig,        ;
			lnI,             ;
			lnOldINTLConfig, ;
			lxObjINTL,       ;
			lxRetVal

		llIsExplicit   = THIS.GetExplicit()
		lnOldINTLConfig= .NULL.
		lnThisConfig   = THIS.GetConfig()
		lxRetVal = .NULL.

		For lnI= 1 to ALEN( laObjects)

*-- Bail for the standard reasons
			If THIS.LoopOut( laObjects[ lnI])
				Loop
			Endif

*-- Currency category localization
			If UPPER( laObjects[ lnI].Baseclass+ " ") $ ccCurrencies AND ;
					"$" $ UPPER( laObjects[ lni].Format) AND ;
					TYPE( "laObjects[ lni].Value") $ "NY"

				Local loDataObject
				loDataObject= laObjects[ lni]
				If loDataObject.Parent.Class="Column"
					loDataObject= loDataObject.Parent
				Endif

				If txPassed2 < 0   &&  localizing back to Original
					If TYPE( "loDataObject.ControlSource") <> "U" AND ;
							!EMPTY(loDataObject.ControlSource)
						Local lcTemp
						lcTemp= ALLTRIM( STRTRAN(loDataObject.ControlSource,"(" + coINTL+ ".oCurrencyStrategy.I("))
						lcTemp= LEFTC( lcTemp, LENC(lcTemp)-2)
						loDataObject.ResetToDefault( "ControlSource")
						loDataObject.ControlSource= lcTemp
					Else
						loDataObject.Value= loDataObject.Value/THIS.nConfig
					Endif
				Else
*-- localizing to new locale
					If TYPE( "loDataObject.ControlSource") <> "U" AND ;
							!EMPTY(loDataObject.ControlSource)
						loDataObject.ControlSource= "(" + coINTL+ ".oCurrencyStrategy.I("+loDataObject.ControlSource+"))"
					Else
						loDataObject.Value= THIS.I(loDataObject.Value)
					Endif
				Endif
			Endif

		Endfor
		Return lxRetVal

	Endfunc

*====================================
*-- cINTLCurrency::GetConfig( )
*====================================
	Function GetConfig( )
		Return THIS.GetConversion()

*====================================
*-- cINTLCurrency::GetConversion( xxx)
*====================================
	Function GetConversion( tcLocale, txOther1, txOther2)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.GetConversion( @tcLocale, @txOther1, @txOther2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null locale
		If ISNULL( tcLocale)
			Return .NULL.
		Endif

		If EMPTY( tcLocale)
			tcLocale=THIS.GetLocale()
		Endif

*-- character only
		If AT_C( TYPE( "tcLocale"), "ODNYTLG")> 0
			Return -1
		Endif

		Local lnRetVal
		lnRetVal= THIS.aConversion[ 1, 2]

		tcLocale= PROPER( tcLocale)

		lnRetVal= 1
		Local lnIndex
		lnIndex= ASCAN( THIS.aConversion, tcLocale)
		If lnIndex<> 0
			lnRetVal= THIS.aConversion[ lnIndex+ 1]
		Endif
		Return lnRetVal

*====================================
*-- cINTLCurrency::I( txPassed1, txPassed2)
*====================================
* Sets properties to default values
*
*-- Numeric value.  Convert.  Done.
	Function I( txPassed1, txPassed2)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.I( @txPassed1, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

		If ISNULL( txPassed1) OR ISNULL( txPassed2)
			Return .NULL.
		Endif

		If TYPE( "txPassed1")$ "YN"
			Return txPassed1 * THIS.GetConversion( THIS.GetLocale(), txPassed2)
		Else
			Return .NULL.
		Endif

*====================================
*-- cINTLCurrency::SetDefaults()
*====================================
* Sets INTL memento properties to default values
*
	Function SetDefaults()
*-- Broadcast first to any hook
		If INTL_HOOK_TEST
			This.oHook.SetDefaults()
		Endif
		This.SetLocale( ccDefaultLocale)
		This.SetConversion( ccDefaultLocale, 1)
		This.SetConfig( THIS.nDefaultConfig)

*====================================
*-- cINTLCurrency::SetConversion( cnx)
*====================================
* txPassed1/2: A locale name & conversion factor
* Returns:  True.
*
	Function SetConversion( tcLocale, tnFactor, txOther)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.SetConversion( @tcLocale, @tnFactor)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

		If ISNULL( tcLocale) OR ISNULL( tnFactor)
			Return .NULL.
		Endif

		Local llRetval, lcLocale, lnFactor
		llRetval=.F.
		lnFactor=0
		lcLocale=''

*-- Resolve parameters intp
		Do CASE
		Case TYPE( "tcLocale")= "C"
			lcLocale= tcLocale
		Case TYPE( "tcLocale")= "N"
			lnFactor= tcLocale
		Endcase

		Do CASE
		Case TYPE( "tnFactor")= "C" AND EMPTY( lcLocale)
			lcLocale= tnFactor
		Case TYPE( "tnFactor")= "N" AND EMPTY( lnFactor)
			lnFactor= tnFactor
		Endcase

		If EMPTY( lnFactor)
			Return .F.
		Endif

		If EMPTY( lcLocale)
			lcLocale=THIS.GetLocale()
		Endif

		If TYPE( "lnFactor")<> "N" OR lnFactor<= 0
			Return llRetval
		Endif

		llRetval=.T.
		lcLocale= PROPER( lcLocale)

		Local lnIndex
		lnIndex= ASCAN( THIS.aConversion, lcLocale)
		If lnIndex=0
			Dimension THIS.aConversion[ ALEN( THIS.aConversion, 1)+ 1, 2]
			lnIndex=ALEN( THIS.aConversion, 1)
			This.aConversion[ lnIndex, 1]= lcLocale
			This.aConversion[ lnIndex, 2]= lnFactor
		Else
			This.aConversion[ lnIndex+ 1]= lnFactor
		Endif

		Return llRetval


Enddefine

*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L D A T A
* Purpose..: Data localization strategy
* Version..: March 25 1996
* Notes....: Configuration integers:
*               [ 1] BoundColumn
*               [ 2] ControlSource
*               [ 4] RowSource
*               [ 8] RecordSource
*               [16] InputMask
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLData AS cINTLStrategy

	Name   = "cINTLData"
	cType  = "Data"
	cAlias = "TradAppInt"
	cTable = ccDefaultStringsTable
	nConfig= 1

*====================================
*-- INTLData::Execute( ax)
*====================================
* Traverse an array of object references
*
	Function Execute( laObj, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.Execute( @laObj, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( laObj)
			Return .F.
		Endif

		Local llIsExplicit, lcObjBaseClass, lnThisConfig, lxRetVal, lcTemp, lnI
		lxRetVal= .NULL.

		llIsExplicit = THIS.GetExplicit()
		lnThisConfig = THIS.GetConfig()

		For lnI= 1 to ALEN( laObj)

*-- Performance note: Cast to a memvar to avoid
*-- repeatedly accessing a property.
			lcObjBaseClass=UPPER( laObj[ lnI].Baseclass+ " ")

*-- Bail if the object doesn't do data
			If ! lcObjBaseClass $ ccDataObjects
				Loop
			Endif

*-- Bail for the standard reasons
			If THIS.LoopOut( laObj[ lnI])
				Loop
			Endif

			Note: Boundcolumn not supported any longer  [smb Feb 11 1997]
			#If .F.
*-- Bound column category localization
				If lcObjBaseClass $ ccBoundColumns AND BITTEST( lnThisConfig, 0)
					lcTemp= THIS.I( laObj[ lnI].BoundColumn, "BoundColumn")
					If LOWER(laObj[ lnI].BoundColumn) <> LOWER(lcTemp)
						laObj[ lnI].ResetToDefault( "BoundColumn")
						laObj[ lnI].BoundColumn= lcTemp
					Endif
				Endif
			#Endif

*-- Control source category localization
			If lcObjBaseClass $ ccControlSources AND BITTEST( lnThisConfig, 1)
				lcTemp= THIS.I( laObj[ lnI].ControlSource, "ControlSource")
				If LOWER(laObj[ lnI].ControlSource) <> LOWER(lcTemp)
					laObj[ lnI].ResetToDefault( "ControlSource")
					laObj[ lnI].ControlSource= lcTemp
				Endif

			Endif

*-- RowSources category localization
			If lcObjBaseClass $ ccRowSources AND BITTEST( lnThisConfig, 2)
				Local lnTemp
				lnTemp= laObj[ lnI].ListIndex
				lcTemp= THIS.I( laObj[ lnI].RowSource, "RowSource")
				If LOWER(laObj[ lnI].RowSource) <> LOWER(lcTemp)
*-- Preserve the listindex property, which is lost when
*-- the rowsource is changed
					Local lnTemp
					lnTemp= laObj[ lnI].ListIndex
					laObj[ lnI].ResetToDefault( "RowSource")
					laObj[ lnI].RowSource= lcTemp
					laObj[ lnI].ListIndex= lnTemp
				Endif
			Endif

*-- RecordSource category localization
			If lcObjBaseClass $ ccRecordSources AND BITTEST( lnThisConfig, 3)
				lcTemp= THIS.I( laObj[ lnI].RecordSource, "RecordSource")
				If LOWER(laObj[ lnI].RecordSource) <> LOWER(lcTemp)
					laObj[ lnI].ResetToDefault( "RecordSource")
					laObj[ lnI].RecordSource= lcTemp
				Endif
			Endif

*-- InputMask category localization
			If lcObjBaseClass $ ccInputMasks AND BITTEST( lnThisConfig, 4)
				lcTemp= THIS.I( laObj[ lnI].InputMask, "InputMask")
				If LOWER(laObj[ lnI].InputMask) <> LOWER(lcTemp)
					laObj[ lnI].ResetToDefault( "InputMask")
					laObj[ lnI].InputMask= lcTemp
				Endif
			Endif

		Endfor
		Return lxRetVal
	Endfunc

	Function I( tcPassed1, tcContext)
		Local lcCookie
		lcCookie= ''
		If EMPTY( tcPassed1) OR ISNULL( tcPassed1) OR TYPE( 'tcPassed1') <> "C"
			Return tcPassed1
		Endif
		If EMPTY( tcContext)
			tcContext= ''
		Else
			lcCookie= "(("+ PROPER( tcContext) + "))"
		Endif

		Return STRTRAN(cINTLStrategy::I( lcCookie+ tcPassed1),lcCookie)
	Endfunc

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L F O N T
* Purpose..: Font localization strategy
* Version..: March 25 1996
* Notes....: Configuration integers:
*               [ 1] FontName & Size
*               [ 2] DynamicFontName & Size
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLFont AS cINTLStrategy

	Name = "cINTLFont"
	cType= "Font"
	nDefaultConfig= 3    && Fonts and DynamicFonts
	nConfig       = 3

	cAlias        = "TradAppInt"
	cTable        = ccDefaultStringsTable

*====================================
*-- INTLFont::Execute( ax)
*====================================
* Traverse an array of object references
*
	Function Execute( laObj, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.Execute( @laObj, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

		If ISNULL( laObj)
			Return .NULL.
		Endif

		Local ARRAY laFonts[ 1, 2]
		Local ;
			lcFontCombo,     ;
			lcObjBaseClass,  ;
			lnBreak,         ;
			lnConfig,        ;
			lnI,             ;
			lnOldINTLConfig, ;
			lxObjINTL,       ;
			lxRetVal

		lxRetVal = .NULL.
		llIsExplicit   = THIS.GetExplicit()
		lnOldINTLConfig= .NULL.
		lnThisConfig   = THIS.GetConfig()

		For lnI= 1 to ALEN( laObj)
*-- Bail for the standard reasons
			If THIS.LoopOut( laObj[ lnI])
				Loop
			Endif

*-- Performance note: Cast to a memvar to avoid
*-- repeatedly accessing a property.
			lcObjBaseClass=UPPER( laObj[ lnI].Baseclass+ " ")

*-- FONT category localization
			Do CASE
			Case lcObjBaseClass $ ccFonts

				If BITTEST( lnThisConfig, 0)
					lcFontCombo= THIS.I( laObj[ lnI].FontName+ ;
						","+ ;
						ALLTRIM( STR( laObj[ lnI].FontSize, 3)), "Font")
					lnBreak    = AT_C( ",", lcFontCombo)
					laObj[ lnI].FontName= LEFTC( lcFontCombo, lnBreak- 1)
					laObj[ lnI].FontSize= VAL( SUBSTRC( lcFontCombo, lnBreak+ 1))
				Endif

				If BITTEST( lnThisConfig, 1) AND ;
						lcObjBaseClass="COLUMN " AND ;
						! EMPTY( laObj[ lnI].DynamicFontName)
*-- Same code as above, basically.
					lcFontCombo= THIS.I( laObj[ lnI].DynamicFontName+ ","+ ;
						ALLTRIM( STR( laObj[ lnI].DynamicFontSize, 3)), "DynamicFont")
					lnBreak    = AT_C( ",", lcFontCombo)
					laObj[ lnI].DynamicFontName= LEFTC( lcFontCombo, lnBreak- 1)
					laObj[ lnI].DynamicFontSize= VAL( SUBSTRC( lcFontCombo, lnBreak+ 1))
				Endif

*-- Supported OLE Controls
			Case lcObjBaseClass = "OLECONTROL "
				Local lcClass
				lcClass= UPPER( laObj[ lni].OleClass)
				Do CASE
*-- TreeView, ListView, TabStrip, StatusBar, and SSTab Controls
				Case lcClass= "COMCTL.TREECTRL"       OR ;
						lcClass= "COMCTL.LISTVIEWCTRL"   OR ;
						lcClass= "TABSTRIP.TABSTRIPCTRL" OR ;
						lcClass= "COMCTL.SBARCTRL"  OR ;
						lcClass= "TABDLG.SSTAB"     OR ;
						lcClass= "THREED.SSPANEL"   OR ;
						lcClass= "THREED.SSOPTION"  OR ;
						lcClass= "THREED.SSFRAME"   OR ;
						lcClass= "THREED.SSCOMMAND" OR ;
						lcClass= "THREED.SSCHECK"

					With laObj[ lni].Object
						lcFontCombo= THIS.I( .Font.Name+ ;
							","+ ;
							ALLTRIM( STR( .Font.Size, 3)), "Font")
						lnBreak    = AT_C( ",", lcFontCombo)
						.Font.Name= LEFTC( lcFontCombo, lnBreak- 1)
						.Font.Size= VAL( SUBSTRC( lcFontCombo, lnBreak+ 1))
					Endwith

				Endcase
			Endcase

		Endfor
		Return lxRetVal

	Endfunc


	Function I( tcPassed1, tcContext)
		Local lcCookie
		lcCookie= ''
		If EMPTY( tcPassed1) OR ISNULL( tcPassed1) OR TYPE( 'tcPassed1') <> "C"
			Return tcPassed1
		Endif
		If EMPTY( tcContext)
			tcContext= ''
		Else
			lcCookie= "(("+ PROPER( tcContext) + "))"
		Endif

		Return STRTRAN(cINTLStrategy::I( lcCookie+ tcPassed1),lcCookie)
	Endfunc



*====================================
*-- cINTLFont::SetConfig( tnPassed)
*====================================
*
	Function SetConfig( txpara1)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.SetConfig( @txpara1)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( txpara1)
			Return .NULL.
		Endif

*-- Character and numeric only
		If AT_C( TYPE( "txPara1"), "--YDT--OGU") > 0
			Return .F.
		Endif

		Local llRetval, lnI
		Local ARRAY laPropsServed[ 2]
		laPropsServed[ 1]= "FontName"          && and size
		laPropsServed[ 2]= "DynamicFontName"   && and size
		llRetval= .F.

		Do CASE
*-- If Empty, set default.
		Case EMPTY( txpara1)
			This.nConfig= 3
			llRetval= .T.

		Case TYPE( "TxPara1")= "N" AND BETWEEN( txpara1, 1, ( 2^ALEN( laPropsServed))- 1)
			This.nConfig= txpara1
			llRetval= .T.

		Case TYPE( "TxPara1")= "C"
			This.nConfig=0
			For lnI=1 TO ALEN( laPropsServed)
				If ATCC( laPropsServed[ lnI], txpara1)> 0
					This.nConfig= BITSET( THIS.nConfig, lnI- 1)
					llRetval= .T.
				Endif
			Endfor
		Endcase

		Return llRetval
	Endfunc


Enddefine

*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L P I C T U R E
* Purpose..: Picture localization strategy
* Version..: March 25 1996
* Notes....: Configuration integers:
*               [ 1] Picture
*               [ 2] DisabledPicture
*               [ 4] DownPicture
*               [ 8] Icon
*               [16] DragIcon
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLPicture AS cINTLStrategy

	Name= "cINTLPicture"
	cType= "Picture"
	nConfig= 9
	cAlias = "TradAppInt"
	cTable = ccDefaultStringsTable

*====================================
*-- INTLPicture::Execute( ax)
*====================================
* Traverse the array of object references
*
	Function Execute( laObj, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.Execute( @laObj, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( laObj)
			Return .NULL.
		Endif
		Local llIsExplicit, lcObjBaseClass, lnThisConfig, lxRetVal, lnI

		lxRetVal = .NULL.

		llIsExplicit= THIS.GetExplicit()
		lnThisConfig= THIS.GetConfig()

		For lnI= 1 to ALEN( laObj)

*-- Performance note: Cast to a memvar to avoid
*-- repeatedly accessing a property.
			lcObjBaseClass=UPPER( laObj[ lnI].Baseclass+ " ")

*-- Bail if the object doesn't do pictures
			If ! lcObjBaseClass $ ccPictureObjects
				Loop
			Endif

*-- Bail for the standard reasons
			If THIS.LoopOut( laObj[ lnI])
				Loop
			Endif

*-- Picture category localization
			If lcObjBaseClass $ ccPictures AND BITTEST( lnThisConfig, 0)
				laObj[ lnI].Picture= THIS.I( laObj[ lnI].Picture, "Picture")
			Endif

*-- DisabledPicture category localization
			If lcObjBaseClass $ ccDownPictures AND BITTEST( lnThisConfig, 1)
				laObj[ lnI].DisabledPicture= THIS.I( laObj[ lnI].DisabledPicture, "DisabledPicture")
			Endif

*-- DownPicture category localization
			If lcObjBaseClass $ ccDownPictures AND BITTEST( lnThisConfig, 2)
				laObj[ lnI].DownPicture= THIS.I( laObj[ lnI].DownPicture, "DownPicture")
			Endif

*-- Icon category localization
			If lcObjBaseClass $ ccIcons AND BITTEST( lnThisConfig, 3)
				laObj[ lnI].Icon= THIS.I( laObj[ lnI].Icon, "Icon")
			Endif

*-- DragIcon category localization
			If lcObjBaseClass $ ccDragIcons AND BITTEST( lnThisConfig, 4)
				laObj[ lnI].DragIcon= THIS.I( laObj[ lnI].DragIcon, "DragIcon")
			Endif
		Endfor
		Return lxRetVal
	Endfunc

	Function I( tcPassed1, tcContext)
		Local lcCookie
		lcCookie= ''

		If EMPTY( tcPassed1) OR ISNULL( tcPassed1) OR TYPE( 'tcPassed1') <> "C"
			Return tcPassed1
		Endif

		If EMPTY( tcContext)
			tcContext= ''
		Else
			lcCookie= "(("+ PROPER( tcContext) + "))"
		Endif

		Return STRTRAN(cINTLStrategy::I( lcCookie+ tcPassed1), lcCookie)
	Endfunc

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L S T R I N G
* Purpose..: String localization strategy
* Version..: March 25 1996
* Notes....: Configuration integers:
*               [ 1] Caption
*               [ 2] Tooltip
*               [ 4] StatusBarText
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLString AS cINTLStrategy

	cAlias= "TradAppInt"
	cTable= ccDefaultStringsTable
	cType = "String"
	lStrategyOpen= .F.
	Name= "cINTLString"
	nConfig= 7
	nDefaultConfig= 7


*====================================
*-- cINTLString::aLang( a)
*====================================
* Return an array of languages supported by this Strategy
* taArray must be passed by reference
*
	Function aLang( taArray)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.aLang( @taArray )
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( taArray)
			Return .NULL.
		Endif

		Local lnRetVal

		lnRetVal= 0

*-- accept arrays only
		If TYPE( "taArray[ 1]")= "U"
			Return lnRetVal
		Endif

*-- open ( and later close) the Strategy
*-- file, if required.
* IF ( ! THIS.lStrategyOpen)  AND !USED( THIS.cAlias)
		If ( ! THIS.lStrategyOpen)  OR !USED( THIS.cAlias)
			If !THIS.OpenStrategy()
				Return 0
			Else
				This.lStrategyOpen= .T.
			Endif
		Endif

		Local ARRAY laFields[ 1]
		If aFields( laFields, THIS.cAlias)> 0
			Local lnI
			For lnI= 1 TO ALEN( laFields, 1)
				If laFields[ lnI, 2]="C" AND laFields[ lnI, 1]<> "CWHERE"
					Dimension taArray[ lnI]
					taArray[ lnI]= PROPER( SUBSTRC( laFields[ lnI, 1], 2))
					lnRetVal= lnRetVal+ 1
				Endif
			Endfor
		Endif

		Return lnRetVal
	Endfunc


*====================================
*-- cINTLString::IsValidLanguage( [ c])
*====================================
*
	Function IsValidLanguage( tcLanguage)

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.IsValidLanguage( @tcLanguage )
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

		Do CASE
		Case ISNULL( tcLanguage)
			Return .NULL.
		Case EMPTY( tcLanguage) OR AT_C( TYPE( "tcLanguage"), "-NYDTL-OGU") > 0
			Return .F.
		Case PROPER( tcLanguage) = PROPER( ccMyLang)
			Return .T.
		Endcase

		tcLanguage= PROPER( tcLanguage)
		Dimension ScratchArray[ 1]
		This.aLang( @ScratchArray)
		Return ASCAN( ScratchArray, tcLanguage)> 0


*====================================
*-- cINTLString::Execute( ax)
*====================================
* Traverse the passed array
*
	Function Execute( laObj, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			This.oHook.Execute( @laObj, @txPassed2)
		Endif

*-- Reject a null parameter
		If ISNULL( laObj)
			Return .NULL.
		Endif

		Local ARRAY laFonts[ 1, 2]
		Local ;
			lcFontCombo, ;
			lcObjBaseClass, ;
			llIsExplicit, ;
			lnConfig, ;
			lnI, ;
			lnOldINTLConfig, ;
			lnThisConfig, ;
			lxObjINTL, ;
			lxRetVal

		llIsExplicit   = THIS.GetExplicit()
		lnOldINTLConfig= .NULL.
		lnThisConfig   = THIS.GetConfig()
		lxRetVal       = .NULL.

*?  ER:  Use an iterator class to iterate
*?  arrays of objects themselves...
		For lnI= 1 to ALEN( laObj)

*-- Bail for the standard reasons
			If THIS.LoopOut( laObj[ lnI])
				Loop
			Endif

*-- Performance note: Cast to a memvar to avoid
*-- repeatedly accessing a property.
			lcObjBaseClass= UPPER( laObj[ lnI].Baseclass+ " ")

			Do CASE
*-- CAPTION category localization
			Case lcObjBaseClass $ ccCaptionObjects
				If BITTEST( lnThisConfig, 0) AND ;
						lcObjBaseClass $ ccCaptions AND ;
						!EMPTY( laObj[ lnI].Caption)

					laObj[ lnI].Caption= THIS.I( laObj[ lnI].Caption)
				Endif

				If BITTEST( lnThisConfig, 1) AND ;
						lcObjBaseClass $ ccToolTips AND ;
						!EMPTY( laObj[ lnI].ToolTipText)

					laObj[ lnI].ToolTipText= THIS.I( laObj[ lnI].ToolTipText)
				Endif

				If BITTEST( lnThisConfig, 2) AND ;
						lcObjBaseClass $ ccStatusBarTexts AND ;
						!EMPTY( laObj[ lnI].StatusBarText)

					laObj[ lnI].StatusBarText= THIS.I( laObj[ lnI].StatusBarText)
				Endif

*-- Supported OLE Controls
				#If ! "3." $ VERSION()
				Case lcObjBaseClass = "OLECONTROL "
					Local lcClass
					lcClass= UPPER( laObj[ lni].OleClass)

					Do CASE
*-- TreeView Control
					Case lcClass= "COMCTL.TREECTRL"
						If laObj[ lni].Object.Nodes.Count> 0
							If BITTEST( lnThisConfig, 0)
*-- Load an array of node references (for faster traversal)
								With laObj[ lni].Object
									Local ARRAY aNodes[ .Nodes.Count]
									Local lnz
									For lnz= 1 TO ALEN( aNodes, 1)
										aNodes( lnz)= .Nodes( lnz)
									Endfor
								Endwith

								For lnz= 1 TO ALEN( aNodes, 1)
									aNodes( lnz).Text= THIS.I( aNodes( lnz).Text)
								Endfor
							Endif
						Endif

*-- ListView Control
					Case lcClass= "COMCTL.LISTVIEWCTRL"
						If laObj[ lni].Object.ListItems.Count > 0
							If BITTEST( lnThisConfig, 0)
*-- Load an array of item references (for faster traversal)
								With laObj[ lni].Object
									Local ARRAY aItems[ .ListItems.Count]
									Local lnz
									For lnz= 1 TO ALEN( aItems, 1)
										aItems( lnz)= .ListItems( lnz)
									Endfor
								Endwith

*-- Localize the caption
								For lnz= 1 TO ALEN( aItems, 1)
									aItems( lnz).Text= THIS.I( aItems( lnz).Text)
								Endfor
							Endif
						Endif

*-- Tabstrip Control
					Case lcClass= "TABSTRIP.TABSTRIPCTRL"
*-- Load an array of page references (for faster traversal)
						If laObj[ lni].Object.Tabs.Count > 0
							With laObj[ lni].Object
								Local ARRAY aPages[ .Tabs.Count]
								Local lnz
								For lnz= 1 TO ALEN( aPages, 1)
									aPages( lnz)= .Tabs( lnz)
								Endfor
							Endwith

*-- Localize the caption
							If BITTEST( lnThisConfig, 0)
*-- Few pages expected so don't bother creating a reference array
								For lnz= 1 TO ALEN( aPages)
									aPages( lnz).Caption= THIS.I( aPages( lnz).Caption)
								Endfor
							Endif

*-- Localize the tooltiptext
							If BITTEST( lnThisConfig, 1)
*-- Few pages expected so don't bother creating a reference array
								For lnz= 1 TO ALEN( aPages)
									aPages( lnz).ToolTiptext= THIS.I( aPages( lnz).ToolTiptext)
								Endfor
							Endif
						Endif

*-- Statusbar Control
					Case lcClass= "COMCTL.SBARCTRL"
*-- Few panels expected so don't bother creating a reference array
*-- Localize the caption
						If BITTEST( lnThisConfig, 0)
							For EACH oPanel IN laObj[ lni].Object.Panels
								oPanel.Text= THIS.I( oPanel.Text)
							Endfor
						Endif

*-- SSTab Control
					Case lcClass= "TABDLG.SSTAB"
*-- Few panels expected so don't bother creating a reference array
*-- Localize the caption
						If BITTEST( lnThisConfig, 0)
							Local lnIndex
*-- SSTab is zero-based
							For lnIndex= 0 TO laObj[ lni].Object.Tabs-1
								laObj[ lni].Object.TabCaption( lnIndex)= THIS.I( laObj[ lni].Object.TabCaption( lnIndex))
							Endfor
						Endif

*-- Threed panel and Option controls
					Case lcClass= "THREED.SSPANEL" OR ;
							lcClass= "THREED.SSOPTION" OR ;
							lcClass= "THREED.SSFRAME" OR ;
							lcClass= "THREED.SSCOMMAND" OR ;
							lcClass= "THREED.SSCHECK"
						If BITTEST( lnThisConfig, 0)
							laObj[ lni].Object.Caption= THIS.I( laObj[ lni].Object.Caption)
						Endif

					Endcase
				Endcase
			#Endif
		Endfor
		Return lxRetVal


*====================================
*-- cINTLString::CreateStrategyTable( [ c])
*====================================
*
	Function CreateStrategyTable( tcFile)
* Create a local Strategy table

*-- Defer first to any hook
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.CreateStrategyTable( @tcFile)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( tcFile)
			Return .NULL.
		Endif


		If TYPE( 'tcFile')= "O" OR ;
				EMPTY( tcFile) OR ;
				TYPE( "tcFile")<> "C"
			tcFile= THIS.cAlias
		Endif

*-- Don't clobber any existing file.  Ever.
		If ! FILE( THIS.GetTable())

			Private jcStr
			jcStr = ccDefaultLanguageField + " C(" + cnStringWidth+ "), "

*-- Recon any INTLLANG
			Local jctest
			jctest= THIS.GetLanguage()
			If TYPE( "jcTest") = "C" AND ;
					NOT EMPTY( jctest) AND ;
					! ( PROPER( jctest) = ccDefaultLanguage OR;
					PROPER( jctest) = ccMyLang )

				jcStr = jcStr + " c" + jctest + " C("+ cnStringWidth+ "), "
			Endif

*-- Recon any wonky default INTLLANG
			If PROPER( ccMyLang)<> ccDefaultLanguage
				jcStr = jcStr + " c" + ALLTRIM( ccMyLang) + " C(" + cnStringWidth+ "), "
			Endif

			jcStr = jcStr + "cWhere M"
			Local lcFileName
			lcFileName= THIS.GetTable()
			Create TABLE &lcFileName ( &jcStr)
			This.CreateStrategyCDX()
*-- Don't assume we want it open
			Use
			Return .T.
		Endif
		Return .F.
	Endfunc


*====================================
*-- cINTLString::CreateStrategyCDX()
*====================================
	Function CreateStrategyCDX()
*) Description.......: PROCEDURE CreateStrategyCDX
*)                     Reindex the strings table
*] Dependencies......: Assumes, for now, that strings is local

*-- Broadcast to hooks
		If INTL_HOOK_TEST
			This.oHook.CreateStrategyCDX()
		Endif

		Local jnOldArea, jlWasUsed, jcStringsFile, jcField, jni, lcOldOrder
		Local ARRAY jaFields[ 1]

		jlWasUsed     = .F.
		jnOldArea     = SELECT( 0)
		jcStringsFile = THIS.GetTable()

		jlWasUsed=USED( "TradAppInt")
		If ! THIS.OpenStrategy( , "NOINDEX EXCLUSIVE")
			Return .F.
		Endif
		Select ("TradAppInt")
		lcOldOrder=ORDER()
		Delete TAG ALL

*-- First tag, all versions, is the cOriginal field
		If TYPE( "TradAppInt"+'.' + ccDefaultLanguageField)<> "U"
			Index ON STRTRAN( STRTRAN( STRTRAN( STRTRAN( STRTRAN( cOriginal, "\<"), "\!"), "\?"), ":"), "=") TAG (ccDefaultLanguageField)
		Endif

		Dimension jaFields[ 1]
		This.aLang( @jaFields)
		For jni=1 TO ALEN( jaFields, 1)
			If TYPE( "jaFields( jni)")= "C"
				jcField= "C"+ jaFields( jni)
				If INLIST( PROPER( jcField), PROPER( ccDefaultLanguageField))
					Loop
				Endif
				Index ON STRTRAN( STRTRAN( STRTRAN( STRTRAN( STRTRAN( &jcField, "\<"), "\!"), "\?"), ":"), "=") TAG &jcField
			Endif
		Endfor

*-- Make sure it's non- EXCLUSIVE, or unused
*-- if originally so
		If jlWasUsed
			Use ( jcStringsFile)
			If ! EMPTY( lcOldOrder)
				Set ORDER TO lcOldOrder
			Endif

		Else
			Use
		Endif

		Select ( jnOldArea)
		Return .T.

*====================================
*-- cINTLString::SetConfig( tnPassed)
*====================================
*
	Function SetConfig( txpara1)

*-- Broadcast to hooks
		If INTL_HOOK_TEST
			This.oHook.SetConfig( txpara1)
		Endif

*-- Reject a null parameter
		If ISNULL( txpara1)
			Return .NULL.
		Endif

*-- Character and numeric only
		If AT_C( TYPE( "txPara1"), "--YDT--OGU") > 0
			Return .F.
		Endif

		Local llRetval, lnI
		Local ARRAY laProps[ 3]
		laProps[ 1]= "Caption"
		laProps[ 2]= "TooltipText"
		laProps[ 3]= "StatusBarText"
		llRetval= .F.

		Do CASE
*-- If Empty, set default.
		Case EMPTY( txpara1)
			This.nConfig= 7
			llRetval= .T.

		Case TYPE( "TxPara1")= "N" AND BETWEEN( txpara1, 1, ( 2^ALEN( laProps))- 1)
			This.nConfig= txpara1
			llRetval= .T.

		Case TYPE( "TxPara1")= "C"
			This.nConfig=0
			For lnI=1 TO ALEN( laProps)
				If ATCC( laProps[ lnI], txpara1)> 0
					This.nConfig= BITSET( THIS.nConfig, lnI- 1)
					llRetval= .T.
				Endif
			Endfor
		Endcase
		If llRetval
			This.LoadStrategies()
		Endif
		Return llRetval
	Endfunc

*====================================
*-- cINTLString::IsInResource(x)
*====================================
* Is the passed item in the resource file?
*
	Function IsInResource( txElement)
		If ISNULL( txElement)
			Return .NULL.
		Endif
		Local llRetval, lcAlias, lcOldExact
		llRetval= .F.
		If TYPE( "txElement") ="C"
			lcAlias= THIS.GetAlias()
*-- Open the resource table again
			If USED( lcAlias) OR THIS.OpenStrategy()
				lcOldExact=SET( "Exact")
				Set EXACT ON
				If KEYMATCH( NoHot(txElement), ;
						TAGNO( ccDefaultLanguageField, ;
						'', ;
						THIS.cAlias), ;
						THIS.cAlias)

					llRetval= .T.
				Endif
				Set EXACT &lcOldExact
			Endif
		Endif
		Return llRetval

*====================================
*-- cINTLString::ResourceInsert( c[c])
*====================================
* Insert the passed item into the resource file
*
	Function ResourceInsert( txPassed, tcWhere)
		If ISNULL( txPassed)
			Return .NULL.
		Endif
		If ISNULL( tcWhere) OR EMPTY( tcWhere)
			tcWhere=""
		Endif

		Local lcAlias, lxTemp, llRetval
		lcAlias= THIS.cAlias
		lxTemp=lcAlias + "."+ccDefaultLanguageField
		lxTemp=&lxTemp

		If TYPE( "txPassed") = TYPE( "lxTemp")
			llRetval= .T.
			Insert INTO (THIS.cAlias) ;
				( (ccDefaultLanguageField)) ;
				VALUES (  txPassed               )
			This.ResourceLogLocation(  txPassed, tcWhere)
		Endif


*====================================
*-- cINTLString::UpdateResource( c[c])
*====================================
* Insert the passed item into the resource file
*
	Function UpdateResource( txPassed, tcWhere)
		If ISNULL( txPassed)
			Return .NULL.
		Endif
		If ISNULL( tcWhere) OR EMPTY( tcWhere)
			tcWhere= ""
		Endif

		Local llRetval
		llRetval= .F.
		If ! THIS.IsInResource( txPassed)
			llRetval= THIS.ResourceInsert( txPassed, tcWhere)
		Else
			If !EMPTY( tcWhere)
				llRetval= THIS.ResourceLogLocation( txPassed, tcWhere)
			Endif
		Endif
		Return llRetval

Enddefine


*//////////////////////////////////////////////////////////////////////////////
* CLASS....: c I N T L R I G H T T O L E F T
* Purpose..: Right-to-Left strategy for Middle Eastern writing systems
* Version..: Feb 6 1997
* Notes....: Configuration integers:
*               [ 1] ON
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLRightToLeft AS cINTLStrategy

	Name   = "cINTLRIGHTTOLEFT"
	cType  = "Righttoleft"
	nConfig= 1

*====================================
*-- INTLRightToLeft::Execute( ax)
*====================================
* Traverse the array of object references
*
	Function Execute( laObj, txPassed2)

*-- Broadcast first to the hooks
		If INTL_HOOK_TEST
			Local lxRetVal
			lxRetVal= THIS.oHook.Execute( @laObj, @txPassed2)
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Endif
		Endif

*-- Reject a null parameter
		If ISNULL( laObj)
			Return .NULL.
		Endif
		Local llIsExplicit, lcObjBaseClass, lnThisConfig, lxRetVal, lnI

		lxRetVal = .NULL.

		llIsExplicit= THIS.GetExplicit()
		lnThisConfig= THIS.GetConfig()

		For lnI= 1 to ALEN( laObj)

*-- Performance note: Cast to a memvar to avoid
*-- repeatedly accessing a property.
			lcObjBaseClass=UPPER( laObj[ lnI].Baseclass+ " ")

*-- Bail if the object doesn't do Right-To-Left
			If lcObjBaseClass $ ccNoRightToLeft
				Loop
			Endif

*-- Bail for the standard reasons
			If THIS.LoopOut( laObj[ lnI])
				Loop
			Endif

*-- Reverse the alignment or ordering sequences
			Do CASE

*-- Secial Checkbox consideration
*-- Flip the Alignment property
			Case lcObjBaseClass= "CHECKBOX "
				If laObj[ lnI].Alignment= 0
					laObj[ lnI].Alignment= 1
				Else
					laObj[ lnI].Alignment= 0
				Endif

*-- Secial Optionbutton consideration
*-- Flip the Alignment property
			Case lcObjBaseClass= "OPTIONBUTTON "
				If laObj[ lnI].Alignment= 0
					laObj[ lnI].Alignment= 1
				Else
					laObj[ lnI].Alignment= 0
				Endif

*-- Columns and Headers are special, with Top/Middle/Bottom
*-- left and right alignments...
			Case lcObjBaseClass= "COLUMN " OR ;
					lcObjBaseClass= "HEADER "
				Do CASE
				Case laObj[ lnI].Alignment= 0 OR ;
						laObj[ lnI].Alignment= 4 OR ;
						laObj[ lnI].Alignment= 7 OR ;
						laObj[ lnI].Alignment= laObj[ lnI].Alignment+ 1

				Case laObj[ lnI].Alignment= 1 OR ;
						laObj[ lnI].Alignment= 5 OR ;
						laObj[ lnI].Alignment= 8 OR ;
						laObj[ lnI].Alignment= laObj[ lnI].Alignment- 1

				Endcase

*-- These controls also have alignments
			Case lcObjBaseClass $ "COMBOBOX EDITBOX LABEL SPINNER "
				If laObj[ lnI].Alignment= 0
					laObj[ lnI].Alignment= 1
				Else
					laObj[ lnI].Alignment= 0
				Endif

*-- Secial Grid consideration
*-- Reverse the Columns
			Case lcObjBaseClass= "GRID "
				Local _lni, _lnj, _lnk
				_lnk= 0
				For _lni= laObj[ lnI].ColumnCount TO (laObj[ lnI].ColumnCount/2) STEP -1
					_lnk= _lnk+ 1
					_lnj=1
					Do WHILE .T.
						If  laObj[ lnI].Columns(_lnj).ColumnOrder = _lni
							laObj[ lnI].Columns(_lnj).ColumnOrder= _lnk
							Exit
						Endif
						_lnj=_lnj+1
					Enddo
				Endfor


*-- Secial PageFrame consideration
*-- Reverse the pages...
*-- ...and don't lose the activepage.
			Case lcObjBaseClass= "PAGEFRAME "
				Local _lni, _lnj, lnActive
				lnActive= laObj[ lnI].ActivePage
				For _lni=1 TO laObj[ lnI].PageCount
					_lnj=1
					Do WHILE .T.
						If  laObj[ lnI].Pages(_lnj).PageOrder = _lni
							laObj[ lnI].Pages(_lnj).PageOrder= 1
							Exit
						Endif
						_lnj=_lnj+1
					Enddo
				Endfor
				laObj[ lni].ActivePage=laObj[ lnI].PageCount- lnActive+ 1

*-- Secial Line consideration
*-- Lineslant!
			Case lcObjBaseClass= "LINE "
				If laObj[ lnI].LineSlant= "\"
					laObj[ lnI].LineSlant= "/"
				Else
					laObj[ lnI].LineSlant= "\"
				Endif

			Endcase

*-- Flip the Objects about a form's vertical axis
			If TYPE("laObj[ lnI].Parent")="U"
				Return lxRetVal
			Endif

			Local loParent
			loParent= laObj[ lnI].Parent

			Do CASE
*-- Do nothing
			Case laObj[ lnI].BaseClass== "COLUMN"

*-- Special Page consideration
			Case loParent.BaseClass== "PAGE "
				laObj[ lnI].Left= loParent.Parent.PageWidth- laObj[ lnI].Left- laObj[ lnI].Width

			Case TYPE("laObj[ lnI].Left")= "U" OR ;
					TYPE("loParent.Width")= "U"

			Case PEMSTATUS(laObj[ lnI], "Left", 1) && Read only

			Otherwise

				laObj[ lnI].Left= loParent.Width- laObj[ lnI].Left- laObj[ lnI].Width
			Endcase

		Endfor
		Return lxRetVal
	Endfunc
Enddefine


*//////////////////////////////////////////////////////////////////////////////
* I N T L T R A V E R S E
*//////////////////////////////////////////////////////////////////////////////
Define CLASS cINTLTraverse AS Custom
	oCurrent  = .NULL.
	cBaseclass= ''
	nObject   = 0
	oHook     = .NULL.

*====================================
*-- cINTLTraverse::Init( o)
*====================================
*
	Function Init( toObject)
		This.oCurrent= toObject
		This.cBaseclass= THIS.oCurrent.BaseClass
		This.Name      = "cINTLTraverse"

*====================================
*-- cINTLTraverse::Next()
*====================================
*
	Function Next
		Local lxRetVal
		lxRetVal= .NULL.

*-- Defer first to any hook
		If !ISNULL( THIS.oHook)
			lxRetVal= THIS.oHook.Next()
			If !ISNULL( lxRetVal)
				Return lxRetVal
			Else
				This.oHook=.NULL.
			Endif
		Endif

		This.nObject=THIS.nObject+ 1
		Local lcbaseClass

		lcbaseClass= THIS.cBaseclass

		Do CASE
		Case lcbaseClass= "Pageframe"

			If THIS.nObject <= THIS.oCurrent.PageCount
				lxRetVal= THIS.oCurrent.Pages( THIS.nObject)
			Endif

			If ISNULL( THIS.oHook) AND;
					THIS.oCurrent.PageCount>0 ;
					AND ! ISNULL( lxRetVal)

				This.oHook=CREATEOBJECT( "cINTLTraverse", @lxRetVal)
			Endif


		Case lcbaseClass="Commandgroup" OR ;
				lcbaseClass="Optiongroup"
			If THIS.nObject <= THIS.oCurrent.ButtonCount
				lxRetVal= THIS.oCurrent.Buttons( THIS.nObject)
			Endif

		Case INLIST( lcbaseClass, ;
				"Container", ;
				"Column", ;
				"Control", ;
				"Page", ;
				"Form", ;
				"Toolbar")
			If THIS.nObject <= THIS.oCurrent.ControlCount
				lxRetVal= THIS.oCurrent.Controls( THIS.nObject)
			Else

				Return .NULL.
			Endif

			If ! ISNULL( lxRetVal) AND ;
					UPPER( lxRetVal.Baseclass) $ ccContainers AND ;
					ISNULL( THIS.oHook) AND;
					THIS.oCurrent.ControlCount>0

				This.oHook=CREATEOBJECT( "cINTLTraverse", @lxRetVal)
* lxRetval=THIS.oHook.Next()
			Endif

		Case lcbaseClass="Grid"
			If THIS.nObject <= THIS.oCurrent.ColumnCount
				lxRetVal= THIS.oCurrent.Columns( THIS.nObject)
			Endif
			If ISNULL( THIS.oHook) AND;
					THIS.oCurrent.ColumnCount>0 ;
					AND ! ISNULL( lxRetVal)
				This.oHook=CREATEOBJECT( "cINTLTraverse", @lxRetVal)
			Endif

		Case lcbaseClass="Formset"
			If THIS.nObject <= THIS.oCurrent.FormCount
				lxRetVal= THIS.oCurrent.Forms( THIS.nObject)
			Endif
			If ISNULL( THIS.oHook) AND;
					THIS.oCurrent.FormCount>0 ;
					AND ! ISNULL( lxRetVal)
				This.oHook=CREATEOBJECT( "cINTLTraverse", @lxRetVal)
			Endif
		Endcase

*-- Skip Ignorables.
		If !ISNULL( lxRetVal) AND ;
				TYPE( "lxRetval")="O" AND ;
				UPPER( lxRetVal.BaseClass+ " ") $ ccIgnoreables
			lxRetVal=THIS.Next()
		Endif

		Return lxRetVal

Enddefine


*!*********************************************
*!
*!       Procedure: NoHot( c)
*!
*!*********************************************
Procedure NoHot
*  Author............: Steven M. Black
*} Project...........: common
*  Created...........: 05/09/92
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: PROCEDURE NoFeatures
*)                     Feed it a string, and it strips out hotkey assignments
*)                     returning the featurless string
*] Dependencies......:
*  Calling Samples...: nohot( <ExpC>)
*  Parameter List....:
*  Returns...........:
*  Major change list.:
	Parameters tcPassedPrompt
	Private lcRetVal
	lcRetVal = tcPassedPrompt
*-- This is the fastest, though not the most legible, way
*-- to code this.
*--                                     Hot Key, Ctrl Enter, Escape
	Return STRTRAN( STRTRAN( STRTRAN( STRTRAN( STRTRAN( lcRetVal, "\<"), "\!"), "\?"), ":"), "=")



*!*********************************************
*!
*!       Procedure: nodelims( c)
*!
*!*********************************************
Procedure nodelims
*  Author............: Steven M. Black
*} Project...........: INTL
*  Created...........: 01/10/94
*  Copyright.........: ( c) Steven Black Consulting, 1994
*) Description.......: PROCEDURE nodelims
*)                     Remove leading and trailing delimiters
*] Dependencies......:
*  Calling Samples...:
*  Parameter List....:
*  Returns...........:
*  Major change list.:

	Parameter tcToUndelim
	Private jcRetVal, jcLeft, jcRight

	jcRetVal= ALLTRIM( tcToUndelim)
	Do WHILE LENC( jcRetVal) >=3
		jcLeft  = LEFTC(  jcRetVal, 1)
		jcRight = RIGHTC( jcRetVal, 1)
		If ( jcLeft= '"' AND jcRight= '"') OR ;
				( jcLeft= "'" AND jcRight= "'") OR ;
				( jcLeft= "[ " AND jcRight= "]")

			jcRetVal= SUBSTRC( jcRetVal, 2, LENC( jcRetVal)- 2)

		Else
			Exit
		Endif

	Enddo
	Return jcRetVal

*====================================
*-- toleft( cc[ n])
*====================================
*  Program...........: TOLEFT.PRG
*  Author............: Steven M. Black
*} Project...........: INTL
*  Created...........: 10/05/93
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: Returns characters from a character expression
*)                     to the left of a specified string
*] Dependencies......: None
*  Calling Samples...: toleft( <expC1>, <expC2>[ , <expN>])
*                      tcSearch     - The string to search for
*                      tcExpression - The string that is searched
*                      tnOccurence  - Which occurence of C1 in C2
*  Parameter List....:
*  Returns...........:
*  Major change list.:
Procedure toleft
	Parameter tcSearch, tcExpression, tnOccurence
	Return LEFTC( tcExpression, ;
		AT_C( tcSearch, ;
		tcExpression, ;
		IIF( EMPTY( tnOccurence), 1, tnOccurence)) - 1)

*====================================
*-- toright( cc[ n])
*====================================
*  Program...........: TORIGHT.PRG
*  Author............: Steven M. Black
*} Project...........: Common
*  Created...........: 10/05/93
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: Returns characters from a character expression
*)                     to the right of a specified string
*] Dependencies......: None
*  Calling Samples...: toright( <expC1>, <expC2>, [ , <expN>])
*  Parameter List....: tcToSearch   - The string to search for
*                      tcExpression - The string to search within
*                      tnOccurence  - Which occurence of C1 in C2
*  Returns...........:
*  Major change list.:
Procedure toright
	Parameter tcToSearch, tcExpression, tnOccurence
	Private xnsplitpos
	xnsplitpos = AT_C( tcToSearch, ;
		tcExpression, ;
		IIF( EMPTY( tnOccurence), ;
		1, ;
		tnOccurence))

	Return IIF( xnsplitpos=0, ;
		"", ;
		RIGHTC( tcExpression, ;
		LENC( tcExpression)- xnsplitpos- LENC( tcToSearch)+ 1))


*====================================
*-- within( ccc[ n[ n]])
*====================================
*  Program...........: WITHIN.PRG
*  Author............: Steven M. Black
*} Project...........: Common
*  Created...........: 10/04/93
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: Returns string contained within two
*)                     others.  Case sensitive
*] Dependencies......:
*  Calling Samples...: within( <expC>, <expC>, <expC> [ , <expN> [ , <expN>]])
*  Parameter List....: tcExpression
*                      tcLeft
*                      tcRight
*                      tnFirstOne
*                      tnFollowing
*  Returns...........:
*  Major change list.:
Procedure within
	Parameter tcExpression, tcLeft, tcRight, tnFirstOne, tnFollowing

	Private lcReturnVal, tnLeftpos
	lcReturnVal = [ ]
	tnLeftpos = AT_C( tcLeft, tcExpression, IIF( EMPTY( tnFirstOne), 1, tnFirstOne))
	If tnLeftpos> 0
		tnLeftpos = tnLeftpos+ LENC( tcLeft)
		If tnLeftpos< LENC( tcExpression)
			lcReturnVal = SUBSTRC( tcExpression, ;
				tnLeftpos, ;
				AT_C( tcRight, ;
				SUBSTRC( tcExpression, tnLeftpos), ;
				IIF( EMPTY( tnFollowing), 1, tnFollowing))- 1)
		Endif
	Endif
	Return lcReturnVal

*====================================
*-- withinc( ccc[ n[ n]])
*====================================
*  Program...........: WITHINC.PRG
*  Author............: Steven M. Black
*} Project...........: Common
*  Created...........: 10/04/93
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: Returns string contained within two
*)                     others.  Case in- sensitive
*] Dependencies......:
*  Calling Samples...: within( <expC>, <expC>, <expC> [ , <expN> [ , <expN>]])
*  Parameter List....: tcExpression
*                      tcLeft
*                      tcRight
*                      tnFirstOne
*                      tnFollowing
*  Returns...........:
*  Major change list.:
Procedure withinc
	Parameter tcExpression,  tcLeft,  tcRight,  tnFirstOne,  tnFollowing
	Private lcRetVal,  lnLeft
	lcRetVal = [ ]
	lnLeft = ATCC( tcLeft, tcExpression, IIF( EMPTY( tnFirstOne), 1, tnFirstOne))
	If lnLeft>0
		lnLeft = lnLeft+ LENC( tcLeft)
		If lnLeft<LENC( tcExpression)
			lcRetVal = SUBSTRC( tcExpression, ;
				lnLeft, ;
				ATCC( tcRight, ;
				SUBSTRC( tcExpression, lnLeft), ;
				IIF( EMPTY( tnFollowing), 1, tnFollowing))- 1)
		Endif
	Endif
	Return lcRetVal



* ///////////////////////////////////
* C O M M O N  start
* ///////////////////////////////////


*!*********************************************
*!
*!       Procedure: NeedInt( c)
*!
*!*********************************************
Procedure needint
*  Author............: Steven M. Black
*  Version...........: 1.2 Mar 12 1995
*} Project...........: INTL
*  Created...........: 02/06/1993
*  Copyright.........: ( c) Steven Black Consulting, 1993
*) Description.......: PROCEDURE needint
*)                     Return .T. if I() is not called in
*)                     the passed string
*] Dependencies......:
*  Calling Samples...: needint( <expC>)
*  Parameter List....:
*  Returns...........:
*  Major change list.:
	Parameter tcPassedString
	Return ! ( LEFTC( tcPassedString, 2) = "I( " OR ( "+ I( " $ tcPassedString) OR ( "=I( " $ tcPassedString) )


*!*********************************************
*!
*!       Procedure: updstrings( cc)
*!
*!*********************************************
Procedure updstrings
*  Author............: STEVEN M Black
*} Project...........: INTL
*  Created...........: 03/06/94
*  Copyright.........: ( c) Steven Black Consulting, 1994
*) Description.......: PROCEDURE updstrings
*)                     Update the strings file
*] Dependencies......:
	Parameter tcString, tcFile
	Private ALL LIKE j*

	If ! SEEK(  NoHot( tcString), "TradAppInt")

		If TYPE( "TradAppInt" + ".cwhere")<> "U"
			Insert INTO ("TradAppInt") ;
				( (ccDefaultLanguageField), cWhere) ;
				VALUES ( ALLTRIM( tcString), tcFile)
		Else
			Insert INTO ("TradAppInt") ;
				( (ccDefaultLanguageField)) ;
				VALUES ( ALLTRIM( tcString))
		Endif

	Else

		If TYPE( ("TradAppInt")+".cwhere")<> "U" AND ( ! tcFile $ ("TradAppInt")+'.cWhere')
			Replace ("TradAppInt")+'.cWhere' WITH (("TradAppInt")+'.cWhere ')+ ;
				CHR( 13) + CHR( 10) + ;
				tcFile
		Endif
	Endif
	Return


*!*********************************************
*!
*!       Procedure: trimpath
*!
*!*********************************************
Function trimpath
	Parameters filename, trim_ext, plattype
	Private at_pos

	If EMPTY( m.filename)
		Return ""
	Endif
	m.at_pos=AT_C( ":", m.filename)
	If m.at_pos>0
		m.filename=SUBSTRC( m.filename, m.at_pos+ 1)
	Endif
	If m.trim_ext
		m.filename=trimext( m.filename)
	Endif
	If m.plattype
		m.filename=IIF( _DOS.OR._UNIX, UPPER( m.filename), LOWER( m.filename))
	Endif
	m.filename=ALLTRIM( SUBSTRC( m.filename, AT_C( "\", m.filename, ;
		MAX( OCCURS( "\", m.filename), 1))+ 1))
	Do WHILE LEFTC( m.filename, 1)=="."
		m.filename=ALLTRIM( SUBSTRC( m.filename, 2))
	Enddo
	Do WHILE RIGHTC( m.filename, 1)=="."
		m.filename=ALLTRIM( LEFTC( m.filename, LENC( m.filename)- 1))
	Enddo
	Return m.filename

*!*********************************************
*!
*!       Procedure: trimext
*!
*!*********************************************
Function trimext
	Parameters filename,plattype
	Private at_pos,at_pos2

	m.at_pos=RATC('.',m.filename)
	If m.at_pos>0
		m.at_pos2=MAX(RATC('T',m.filename),RATC(':',m.filename))
		If m.at_pos>m.at_pos2
			m.filename=LEFTC(m.filename,m.at_pos-1)
		Endif
	Endif
	If m.plattype
		m.filename=IIF(_DOS.OR._UNIX,UPPER(m.filename),LOWER(m.filename))
	Endif
	Return ALLTRIM(m.filename)

* END trimext



*!*********************************************
*!
*!       Procedure: trimfile
*!
*!*********************************************
Function trimfile
	Parameters filename,plattype
	Private at_pos

	m.at_pos=RATC('\',m.filename)
	m.filename=ALLTRIM(IIF(m.at_pos=0,m.filename,LEFTC(m.filename,m.at_pos)))
	If m.plattype
		m.filename=IIF(_DOS.OR._UNIX,UPPER(m.filename),LOWER(m.filename))
	Endif
	Return m.filename

* END trimfile


*!*********************************************
*!
*!       Procedure: wordsearch
*!
*!*********************************************
Function WordSearch
	Parameters find_str, searchfld, ignoreword, returnmline, occurance
	Private var_type, memodata, memline, memline2, str_data, lastmline
	Private matchcount, linecount, linecount2, at_mline, at_mline2, mline2
	Private cr, lf, lf_pos, lf_pos2, at_pos

	m.cr=CHR( 13)
	m.lf=CHR( 10)
	If PARAMETERS()<=1
		If TYPE( "OBJTYPE")=="N".AND.TYPE( "CENTER")=="L"
			m.searchfld=( OBJTYPE=1)
		Else
			m.searchfld=dfltfld()
		Endif
	Endif
	If TYPE( "m.returnmline")=="N"
		m.returnmline=.T.
	Endif
	Do CASE
	Case TYPE( "m.occurance")#"N"
		m.occurance=1
	Case m.occurance<0
		Return IIF( m.returnmline, 0, CHR( 0))
	Endcase
	m.var_type=TYPE( "m.searchfld")
	Do CASE
	Case m.var_type=="L"
		If m.searchfld
			If EMPTY( SETUPCODE)
				Return IIF( m.returnmline, 0, CHR( 0))
			Endif
			m.memodata=SETUPCODE
			m.searchfld="SETUPCODE"
		Else
			If EMPTY( COMMENT)
				Return IIF( m.returnmline, 0, CHR( 0))
			Endif
			m.memodata=COMMENT
			m.searchfld="COMMENT"
		Endif
	Case m.var_type=="C"
		m.memodata=EVALUATE( m.searchfld)
		If EMPTY( m.searchfld)
			Return IIF( m.returnmline, 0, CHR( 0))
		Endif
	Otherwise
		Return IIF( m.returnmline, 0, CHR( 0))
	Endcase
	m.find_str=ALLTRIM( m.find_str)
	If EMPTY( m.find_str).OR.EMPTY( m.memodata).OR.m.memodata==CHR( 0)
		Return IIF( m.returnmline, 0, CHR( 0))
	Endif
	m.memline2=""
	m.lastmline=_MLINE
	m.at_mline=0
	m.at_mline2=0
	m.mline2=0
	m.lf_pos=0
	m.lf_pos2=0
	m.matchcount=0
	m.linecount=0
	m.linecount2=0
	m.memodata=m.lf+ m.memodata
	_Mline=ATCC( m.lf+ m.find_str, m.memodata)
	If _MLINE=0
		m.memodata=m.cr+ SUBSTRC( m.memodata, 2)
		_Mline=ATCC( m.cr+ m.find_str, m.memodata)
		If _MLINE=0
			_Mline=m.lastmline
			Return IIF( m.returnmline, 0, CHR( 0))
		Endif
	Endif
	Do WHILE .T.
		Do CASE
		Case m.occurance>0.AND._MLINE>=LENC( m.memodata)
			Exit
		Case _MLINE>=LENC( m.memodata)
			m.occurance=- 1
		Otherwise
			m.at_mline=_MLINE
			m.memline=ALLTRIM( MLINE( m.memodata, 1, _MLINE))
			m.lf_pos=AT_C( m.lf, SUBSTRC( m.memodata, m.at_mline+ 1, LENC( m.memline)))
			If m.lf_pos>0
				m.memline=ALLTRIM( LEFTC( m.memline, m.lf_pos- 1))
			Endif
			m.str_data=SUBSTRC( m.memline, LENC( m.find_str)+ 1, 1)
			m.at_pos=ATCC( m.find_str, m.memline)
			If m.at_pos#1.OR.( .NOT.m.ignoreword.AND..NOT.EMPTY( m.str_data))
				m.at_pos=0
				m.memodata=m.lf+ SUBSTRC( m.memodata, _MLINE)
				_Mline=ATCC( m.lf+ m.find_str, m.memodata)
				If _MLINE>0
					Loop
				Endif
				m.memodata=m.cr+ SUBSTRC( m.memodata, 2)
				_Mline=ATCC( m.cr+ m.find_str, m.memodata)
				If _MLINE>0
					Loop
				Endif
				If m.occurance>0
					Exit
				Endif
			Endif
			m.matchcount=m.matchcount+ 1
			If m.matchcount<m.occurance.OR.m.occurance=0
				If m.at_pos=1.AND.( m.ignoreword.OR.EMPTY( m.str_data))
					m.mline2=_MLINE
					m.at_mline2=m.at_mline
					m.memline2=m.memline
					m.lf_pos2=m.lf_pos
					m.linecount2=m.linecount
				Endif
				If BETWEEN( _MLINE, 1, LENC( m.memodata))
					_Mline=_MLINE- 2
					m.linecount=m.linecount+ _MLINE
					Loop
				Endif
			Endif
		Endcase
		If m.occurance<=0
			If m.mline2=0
				Return IIF( m.returnmline, 0, CHR( 0))
			Endif
			_Mline=m.mline2
			m.at_mline=m.at_mline2
			m.memline=m.memline2
			m.lf_pos=m.lf_pos2
			m.linecount=m.linecount2
			m.occurance=1
		Endif
		m.mline2=_MLINE
		_Mline=m.lastmline
		m.at_pos=0
		m.str_data=SUBSTRC( m.memline, LENC( m.find_str)+ 1)
		If m.ignoreword.AND..NOT.LEFTC( m.str_data, 1)==" "
			m.at_pos=AT_C( " ", m.str_data)
			If m.at_pos>0
				m.str_data=SUBSTRC( m.str_data, m.at_pos+ 1)
			Endif
		Endif
		m.str_data=ALLTRIM( m.str_data)
		If .NOT.m.returnmline
			Return m.str_data
		Endif
		m.returnmline=m.mline2- m.at_mline+ 1- IIF( m.lf_pos>0, 1, 0)
		Return m.at_mline+ m.linecount
	Enddo
	_Mline=m.lastmline
	Return IIF( m.returnmline, 0, CHR( 0))
* END wordsearch


Function dfltfld

	If TYPE( "NAMECHANGE")=="L" .AND. OBJTYPE= 1
		Return "SETUP"
	Endif
	If TYPE( "OUTFILE")=="M" .OR. TYPE( "PTXDATA")=="M"
		Return "NAME"
	Endif
	Return "COMMENT"


* ///////////////////////////////////
* C O M M O N  end
* ///////////////////////////////////

*-- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*-- INTL Revision Notes
*-- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*-- New in version 3.0
*--   Multicurrency support
*--   INTL classes can be chained
*--   [ removed] Support for VFP builders
*--   Support for VFP class browser addins
*--   Single- source, multi- version
*--   Support for object INTL properties
*--   Push and Pop INTL Class settings
*--   Trailing ":" and "=" now considered spurrious.
*--
*-- New in version 2.6c
*--   INTL no longer localizes PICTURE clauses.  If you
*--   want to override this, look for the following codr
*--   and remove the comment on the REPLACE statement
*--
*--      *-- Picture clauses are localizable
*--      CASE objtype = cnSayGet AND ;
*--        objcode >= 1
*--
*--        IF oktoint( picture)
*--          * REPLACE picture WITH IntlEnvlp( picture)
*--        ENDIF
*--
*--        =Msg_Err()
*--        LOOP
*--
*--
*-- New in version 2.6
*--   New *:INTL EXPLICIT directives allow subtle same- language
*--   variants, such as ZIP and POSTAL CODE, when localizing
*--   applications with only slight differences.
*--
*--   UNIX compatibility
*--
*--   *:INTL IGNORE works in menu setup snippet
*--
*--   Bug fix: In some circumstances, *:INTL ALIGN LEFT or
*--            *:INTL ALIGN CENTER setup directives were
*--            ineffective
*--
*-- New in version 2.53
*--   _INTLLang in CONFIG.FP was not being
*--   respected for generate- time localizations. Fixed.
*--
*-- New in version 2.5
*--   Full Macintosh support
*--   INTLMENU and INTL consolidated
*--
*-- New in Version 1.35
*--   Fix:  Intl and i() now don't clobber the color of
*--         right and center- aligned text.
*--
*--   Hint: To make text on box borders behave, use
*--         a *:INTL TEXT ON LINE in the text comment. This assumes
*--         makes the text aligned left.
*--
*--   Fix:  Updating strings table at generation of run- time
*--         version now functions properly
*--
*--   Fix:  INTL sometimes didn't localize error and
*--         message strings
*--
*--   Support "*:INTLALIGN [ LEFT|RIGHT|CENTER]" ( old)
*--       and "*:INTL ALIGN [ LEFT|RIGHT|CENTER]" ( new)
*--       in the setup and comment snippets.  New method
*--       is more consistent, while still supporting the
*--       old syntax.
*--
*-- Support for object exceptions ( i.e. skip certain objects)
*--       with either
*--         _INTLExcept= <cExcptStr>     in config.fp
*--         m._INTLExcept = <cExcptStr>  generate- time memvar, overrides
*--                                      config.fp directive
*--         *:INTL EXCEPT <cExcptStr>    in setup snippet, *combined*
*--                                      with remanent of config.fp or
*--                                      memvar values.
*--       where <cExeptStr> can contain one or any of the following
*--       strings or combinations:  "SAY", "POPUP".
*--
*-- New in Version 1.34
*--   Better Demo behavior and control
*--   Misc bug fixes
*--   envlp() renamed IntlEnvlp()
*--
*-- New in Version 1.33
*--   Support for refreshing the strings table at
*--   generation of run- time programs.  A new directive,
*--   _INTLUpdate in config.fp, or a m._INTLUpdate override
*--   is either OFF or ON.
*--
*-- New in Version 1.32
*--   Workaround for FoxPro bug involving SAVE and
*--   RESTORE MACRO when certain CONFIG.FP/FPW statements
*--   are present.
*--
*--   Fixed a problem where somehow just LF terminates MESSAGE
*--   and ERROR expressions.
*--
*-- New in Version 1.31
*--   Bug fix for text to the right of CB and IB when
*--          Growth is to the left
*--
*-- New in Version 1.30
*--   *:INTL FREE comment directive allows strings to
*--          grow without regard to other objects


***********************************************************************
* E N H A N C E M E N T   R E Q U E S T S
***********************************************************************
*  SetStrings, GetStrings
*  Config which tolerances to show.          [ arm 4.25.95]
*  Add fields to strings table.              [ arm 4.25.95]
*  Localize method code.                     [ arm 4.25.95]
*  Prevent multi- instancing the INTL object. [ arm 4.26.95]
*  Conversion manager
*



***********************************************************************
* P R O P O S E D
***********************************************************************
Function warning
	Parameters cmnd_str, operand

	m.warnings=m.warnings+ 1
	If TYPE( "m.cmnd_str")#"C"
		Return m.warnings
	Endif
	If TYPE( "m.operand")=="C"
		m.operand=STRTRAN( m.operand, " ", "")
		If LEFTC( m.operand, 1)=="."
			m.operand=SUBSTRC( m.operand, 2)
		Endif
		m.cmnd_str=m.cmnd_str+ " '"+ m.operand+ "' not found"
	Endif
	If TYPE( "m.fscxbase")=="C".AND..NOT.EMPTY( m.fscxbase)
		m.cmnd_str=m.cmnd_str+ "  [ "+ trimpath( m.fscxbase)+ "]"
	Endif
	Wait CLEAR
	If TYPE( "m.autohalt")=="C".AND.m.autohalt=="OFF"
		Wait LEFTC( m.cmnd_str, 254) WINDOW NOWAIT
		Return m.warnings
	Endif
	If _FOX26.OR..NOT.EMPTY( _FOX25REV)
		m.cmnd_str='GENSCRNX Warning Mode - {C}ancel  {S}uspend  {I}gnore'+ CHR( 13)+ ;
			CHR( 13)+ m.cmnd_str
	Endif
	Clear TYPEAHEAD
	Wait LEFTC( m.cmnd_str, 254) WINDOW
	Do CASE
	Case MDOWN()
		=.F.
	Case UPPER( CHR( LASTKEY()))=="I"
		Return m.warnings
	Case UPPER( CHR( LASTKEY()))=="S"
		m.lasterror=ON( "ERROR")
		On ERROR
		Wait CLEAR
		Clear TYPEAHEAD
		m.lastcursr=SET( "CURSOR")
		Activate WINDOW Command
		Set ESCAPE ON
		Suspend
		Set ESCAPE OFF
		Set CURSOR &lastcursr
		On ERROR &lasterror
		Return m.warnings
	Endcase
	m.autorun="OFF"
*  DO cleanup
	Cancel
* END warning

Function IsTag ( tcTagName, tcAlias)
*-- Receives a tag name and an alias ( which is optional)
*-- and returns .T. if the tag name exists in the alias.
*-- If no alias is passed, the current alias is assumed.
	Local llIsTag, ;
		lcTagFound

	If PARAMETERS() < 2
		tcAlias = ALIAS()
	Endif

	If EMPTY( tcAlias)
		Return .F.
	Endif

	llIsTag = .F.
	tcTagName = UPPER( ALLTRIM( tcTagName))

	lnTagNum = 1
	lcTagFound = TAG( lnTagNum, tcAlias)
	Do WHILE !EMPTY( lcTagFound)
		If UPPER( ALLTRIM( lcTagFound)) == tcTagName
			llIsTag = .T.
			Exit
		Endif
		lnTagNum = lnTagNum + 1
		lcTagFound = TAG( lnTagNum, tcAlias)
	Enddo

	Return llIsTag
