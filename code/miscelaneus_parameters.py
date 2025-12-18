from core import *

class Miscelaneus_Parameters(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['cli_formatting_set_handling', 'cli_screening_set_handling', 'incoming_call_control_parameter',
                 'isup_screening_mask', 'licence_and_feature_handling', 'number_modif_formating_set',
                 'outgoing_call_control_parameter', 'scp_call_control_parameters']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        if hoja == 'licence_and_feature_handling':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion="ON", key= 6, df_version= df_version)
        else:
            dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "cli_formatting_set_handling":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                   CL - Calling Line Identity Handling
            # CLI INTERROGATE CLI FORMATTING SET   :   ZCLI:NCLISET=DEFAULT;
            # CLC CREATE CLI FORMATTING SET   :   ZCLC:NNSET=BSSAP;
            # CLM MODIFY CLI FORMATTING SET   :   ZCLM:NCLISET=DEFAULT:UNU=CGPARTY,HCI=ORIGIN,TREE=,SI=PASS,PI=PASS,IC=PASS,NPI=PASS,:CGRSTAT=UNK,CDRSTAT=UNK,DTON=NOTEX,:CFI=NAT,SI=PASS,PI=PASS,IC=PASS,NPI=PASS,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9835186","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CLI_FORMATTING_SET_NAME_-NCLISET-',  'CLI_FORMATING_SET_NUMBER_-CLISET-',
                      'NEW_CLI_FORMATTING_SET_NAME_-NNSET- !', 'NUMBER_USED_AS_CLI_-UNU-',  'HANDLING_IF_CONV_IS_IMPOSSIBLE_-HCI-',
                      'CM_ANALYSIS_TREE_-TREE-', 'COMMON_SCREENING_INDICATOR_-SI-', 'COMMON_PRESENTATION_INDICATOR_-PI-',
                      'COMMON_INCOMPLETE_INDICATOR_-IC-',   'COMMON_NUMBERING_PLAN_INDICATOR_-NPI-', 'CALLING_PARTY_ROAM._STATUS_-CGRSTAT-',
                      'CALLED_PARTY_ROAM._STATUS_-CDRSTAT-', 'TYPE_OF_DIALLED_NUMBER_-DTON-', 'CLI_FORMAT_INSTRUCTION_-CFI-',
                      'SCREENING_INDICATOR_-SI-',    'PRESENTATION_INDICATOR_-PI-', 'INCOMPLETE_INDICATOR_-IC-',   'NUMBERING_PLAN_INDICATOR_-NPI-']

            NCLISET = llaves[2]
            CLISET = llaves[3]
            NNSET = llaves[4]
            UNU = llaves[5]
            HCI = llaves[6]
            TREE = llaves[7]
            SI = llaves[8]
            PI = llaves[9]
            IC = llaves[10]
            NPI = llaves[11]
            CGRSTAT = llaves[12]
            CDRSTAT = llaves[13]
            DTON = llaves[14]
            CFI = llaves[15]
            SCREENING_INDICATOR = llaves[16]
            PRESENTATION_INDICATOR = llaves[17]
            INCOMPLETE_INDICATOR = llaves[18]
            NUMBERING_PLAN_INDICATOR = llaves[19]

            if accion == "CREATE":
                mml = []
                mml_activate = ['ZCLI:NCLISET=DEFAULT;']
                cli_name = ""
                cli_cgr = ""
                cli_cdr = ""


                cont=0
                for index, row in dataframe.iterrows():

                    # ZCLC:NNSET=BSSAP;
                    """
                        CLC: NNSET =<new cli formatting set name> |
                        [[NCLISET =<template cli formatting set name> |
                        CLISET =[<template cli formatting set number>] |
                        0 def];
                    """
                    if str(dataframe[NCLISET][index]) != cli_name :
                        cli_name =  str(dataframe[NCLISET][index])
                        mml_command = "ZCLC:"
                        mml_command = Core.formar_mml(mml_command, parametro="NNSET",valor=dataframe[NNSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCLISET",valor=dataframe[NCLISET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLISET",valor=dataframe[CLISET][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZCLI:NCLISET=DEFAULT;
                    """
                        CLI: (NCLISET =<cli formatting set name>... |
                        CLISET =<cli formatting set number>...):
                        [(CGRSTAT =<calling party roaming status>) |
                        [CDRSTAT =<called party roaming status>]];
                    """
                    if str(dataframe[NCLISET][index]) == cli_name :
                        if str(dataframe[CGRSTAT][index]) != cli_cgr :
                            cli_cgr = str(dataframe[CGRSTAT][index])

                        if str(dataframe[CDRSTAT][index]) != cli_cdr :
                            cli_cdr = str(dataframe[CDRSTAT][index])
                            mml_command_activate = "ZCLI:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NCLISET",valor=dataframe[NCLISET][index],separador=",", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CLISET",valor=dataframe[CLISET][index],separador=":", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CGRSTAT",valor=dataframe[CGRSTAT][index],separador=",", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CDRSTAT",valor=dataframe[CDRSTAT][index],separador=";", comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1


                    # ZCLM:NCLISET=DEFAULT:UNU=CGPARTY,HCI=ORIGIN,TREE=,SI=PASS,PI=PASS,IC=PASS,NPI=PASS,:CGRSTAT=UNK,CDRSTAT=UNK,DTON=NOTEX,:CFI=NAT,SI=PASS,PI=PASS,IC=PASS,NPI=PASS,:;
                    """
                        CLM:
                        (NCLISET =<cli formatting set name>... |
                        CLISET =<cli formatting set number>...):
                        [NNSET =<new name of cliset> |
                        UNU =<number used as cli> |
                        HCI =<handling if conv is impossible> |
                        TREE =<cm analysis tree> |
                        SI =<common screening indicator> |
                        PI =<common presentation indicator> |
                        IC =<common incomplete indicator>|
                        NPI =<common numbering plan indicator>] ...:
                        [CGRSTAT =<calling party roaming status>... |
                        CDRSTAT =<called party roaming status>... |
                        DTON =<type of dialled number>...] ...:
                        [CFI =<cli format instruction> |
                        SI =<screening indicator> |
                        PI =<presentation indicator> |
                        IC =<incomplete indicator>|
                        NPI =<numbering plan indicator>] ...;
                    """
                    if str(dataframe[NCLISET][index]) != "nan":  # or str(dataframe[NCLISET][index]) != "DEFAULT":
                        mml_command = "ZCLM:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCLISET",valor=dataframe[NCLISET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLISET",valor=dataframe[CLISET][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NNSET",valor=dataframe[NNSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UNU",valor=dataframe[UNU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HCI",valor=dataframe[HCI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SI",valor=dataframe[SI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PI",valor=dataframe[PI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IC",valor=dataframe[IC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NPI",valor=dataframe[NPI][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGRSTAT",valor=dataframe[CGRSTAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDRSTAT",valor=dataframe[CDRSTAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DTON",valor=dataframe[DTON][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CFI",valor=dataframe[CFI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SI",valor=dataframe[SCREENING_INDICATOR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PI",valor=dataframe[PRESENTATION_INDICATOR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IC",valor=dataframe[INCOMPLETE_INDICATOR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NPI",valor=dataframe[NUMBERING_PLAN_INDICATOR][index],separador=",;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    #mml_activate.append(mml_command_activate)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "cli_screening_set_handling":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # CL - Calling Line Identity
            # CLP INTERROGATE CLI SCREENING SET:    ZCLP:NAME=DEFAULT:;
            # CLE MODIFY CLI SCREENING SET   :
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9835186","green"))

            llaves = [ ]
            cont=0

            llaves = ['Unnamed: 0', 'ACTION $', 'CLI_SCREENING_SET_NAME_-NAME-',      'INDEX_OF_THE_SCREENING_SET_-NUMBER-',
                      'NEW_CLI_SCREENING_SET_NAME_-NNSET-',  'PRIMARY_DIRECTORY_NUMBER_TYPE_-TYPE-',
                      'OPERATOR_NUMBER_-OPN- !',  'SINGLE_PRIMARY_DIRECTORY_NUMBER_-DN-',
                      'PBX_VOLUME_FOR_THE_SINGLE_PRIMARY_DN_-PBXVOL-',   'PRIMARY_DIRECTORY_NUMBER_LOWER_LIMIT_-DNL-',
                      'PRIMARY_DIRECTORY_NUMBER_UPPER_LIMIT_-DNU-',   'MINIMUM_DIGITS_FOR_THE_EXTENSION_NUMBER_-MINDIG-',
                      'MAXIMUM_DIGITS_FOR_THE_SCREENED_NUMBER_-MAXDIG-',  'CONVERT_THE_SCREENED_NUMBER_TO_INTERNATIONAL_FORMAT_-CNVTOINT-',
                      'SCREENING_FOR_A_FORWARDED_CALL_-FWSCR-',     'ADDITIONAL_DIRECTORY_NUMBER_-ADDNO-',
                      'OPN_PARAMETER_USE_AS_SCREENED_NUMBER_-OPNTOCLI-',  'AREA_CODE_-AREACODE-', 'COUNTRY_CODE_-CC_CODE-',
                      'USE_THE_FIS_AND_LAS_PARAMETERS_IN_THE_SCREENING_-USFISLAS-', 'NORMALIZE_CLI_AND_OCD_WITH_PBX-FORWARDED_CALLS_-NORMNBRS-',
                      'CONVERSION_TO_INTERNATIONAL_FORMAT_AFTER_SCREENING_-INTDNFC-', 'ADDITIONAL_CG_PARTY_IS_NOT_FILLED_WITH_OPNTOCLI_-NOACGPN-',
                      'EXTENSION_IS_SCREENED_AGAINST_ADDNOS_-EXTWADDN-',  'ACCEPT_OPN_IF_IT_DOES_NOT_BEGIN_WITH_THE_AREACODE-DN_-ACCOPN-',
                      'COPY_CLI_TO_ACLI_AFTER_SCREENING_-CLITACLI-', 'COPY_THE_SCREENED_RDN_TO_CLI_WHEN_PBX-FORWARDING_-RDNTOCLI-',
                      'THE_SCREENING_STATUS_OF_A_NON-SCREENED_NUMBER_-STWSKIPS-',     'SKIP_SCREENING_LEAVING_NUMBER_UNTOUCHED_-SKIPSCRI-',
                      'DN_CONVERTED_TO_INT_FORMAT_FOR_CHA', 'SET_PREFIX_TO_CLI_IN_ACGPN',
                      'SET_PRES._REST._FOR_EMPTY_NUMBER',   'Skip_screening_leaving_number_untouched_-SKIPSCRI-']

            NAME = llaves[2]
            NUMBER = llaves[3]
            NNSET = llaves[4]
            TYPE = llaves[5]
            OPN = llaves[6]
            DN = llaves[7]
            PBXVOL = llaves[8]
            DNL = llaves[9]
            DNU = llaves[10]
            MINDIG = llaves[11]
            MAXDIG = llaves[12]
            CNVTOINT = llaves[13]
            FWSCR = llaves[14]
            ADDNO = llaves[15]
            OPNTOCLI = llaves[16]
            AREACODE = llaves[17]
            CC_CODE = llaves[18]
            USFISLAS = llaves[19]
            NORMNBRS = llaves[20]
            INTDNFC = llaves[21]
            NOACGPN = llaves[22]
            EXTWADDN = llaves[23]
            ACCOPN = llaves[24]
            CLITACLI = llaves[25]
            RDNTOCLI = llaves[26]
            STWSKIPS = llaves[27]
            SKIPSCRI = llaves[28]
            DN_CONVERTED_TO_INT_FORMAT_FOR_CHA= llaves[29]
            SET_PREFIX_TO_CLI_IN_ACGPN= llaves[30]
            SET_PRES_REST_FOR_EMPTY_NUMBER= llaves[31]
            SKIPSCRI = llaves[32]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # CLP INTERROGATE CLI SCREENING SET:
                    # ZCLP:NAME=DEFAULT:;
                    """
                        ZCLP: ([ NAME = <name of the screening set>],
                        [ NUMBER = <index of the screening set>]);
                    """
                    if str(dataframe[NAME][index]) != 'nan':
                        mml_command_activate = "ZCLP:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NUMBER",valor=dataframe[NUMBER][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # CLE MODIFY CLI SCREENING SET:
                    #
                    """
                        CLE: ( NAME = <name of the screening set> |
                        NUMBER = <index of the screening set> ):
                        [ NNSET = <New name of the CLI screening set> ],
                        [ TYPE= <Primary directory number type> (Single/Range) ],
                        [ OPN = <Operator Number> ] :
                        ( DN = <Single Primary Directory Number> |
                        DNL = <Primary Directory Number Lower Limit>,
                        DNU = <Primary Directory Number Upper Limit> ),
                        [ PBXVOL = <PBX Volume for the Single Primary DN | # > ],
                        [ AREACODE = <Area Code|#> ],
                        [ CCODE = <Country Code|#> ]:
                        [ MINDIG = <Minimum digits for the extension number> ],
                        [ MAXDIG = <Maximum digits for the screened number | (OPN/LOPN/ROPN) > ],
                        [ CNVTOINT = <Convert the screened number to international format> ],
                        [ FWSCR = <Screening for a forwarded call (N/CLI/RDN)> ],
                        [ INTDNFC = <Conversion to international format after screening> ],
                        [ OPNTOCLI = <Use the Operator Number as CLI> ],
                        [ NOACGPN = <Additional cg party is not filled with opntocli> ],
                        [ USFISLAS = <Use the fis and las parameters in the screening> ],
                        [ NORMNBRS = <Normalize cli and ocd with pbx-forwarded calls> ],
                        [ EXTWADDN = <Extension is screened against ADDNOs> ],
                        [ ACCOPN = <Accept OPN if it does not begin with the AreaCode+DN> ]
                        [ CLITACLI = <Copy CLI to ACLI after screening> ],
                        [ RDNTOCLI = <Copy the screened RDN to CLI when PBX-forwarding> ],
                        [ STWSKIPS = <The screening status of a non-screened number
                        (NOSC/UPVP/NP/KEEP)> ];
                    """
                    if str(dataframe[NAME][index]) != 'nan':
                        mml_command = "ZCLE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NUMBER",valor=dataframe[NUMBER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NNSET",valor=dataframe[NNSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPN",valor=dataframe[OPN][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DN",valor=dataframe[DN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DNL",valor=dataframe[DNL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DNU",valor=dataframe[DNU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PBXVOL",valor=dataframe[PBXVOL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AREACODE",valor=dataframe[AREACODE][index],separador="", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CCODE",valor=dataframe[CC_CODE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MINDIG",valor=dataframe[MINDIG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MAXDIG",valor=dataframe[MAXDIG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CNVTOINT",valor=dataframe[CNVTOINT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FWSCR",valor=dataframe[FWSCR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INTDNFC",valor=dataframe[INTDNFC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPNTOCLI",valor=dataframe[OPNTOCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOACGPN",valor=dataframe[NOACGPN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="USFISLAS",valor=dataframe[USFISLAS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NORMNBRS",valor=dataframe[NORMNBRS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EXTWADDN",valor=dataframe[EXTWADDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACCOPN",valor=dataframe[ACCOPN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLITACLI",valor=dataframe[CLITACLI][index],separador=",", comillas=",")
                        mml_command = Core.formar_mml(mml_command, parametro="RDNTOCLI",valor=dataframe[RDNTOCLI][index],separador=",", comillas=",")
                        mml_command = Core.formar_mml(mml_command, parametro="STWSKIPS",valor=dataframe[STWSKIPS][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'incoming_call_control_parameter':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #           CP - Call Control Parameters Handling
            # # CPI INTERROGATE PARAMETER SET:    ZCPI:IN:NCCP=MAS:;
            # CPC CREATE INCOMING PARAMETER SET:   ZCPC:MAS:RESGR=2:INQLOC=0::PREACM=N;
            # CPM MODIFY INCOMING PARAMETER SET:   ZCPM:NCCP=MAS:RESGR=2:INQLOC=0:ASKCLI=N,ASKCPC=N,NOASK=N,OWN=Y,VPS=N,CLIS=Y,CLIA=N,PROG=N,NATCLI=N,GMSC=N,NCLIC=N,CLIT=N,
            #                                           CALLNS=N,RABIU=Y,RABSERV=N,RABER=N,PREVTMR=10,ACTCOL=N,IGNOREARR=N,::::::;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985605","green"))

            llaves = ['Unnamed: 0','ACTION $',
                      'NAME_OF_PARAMETER_SET_-NCCP- !',
                      'END_OF_SELECTION_ANALYSIS_RESULT_GROUP_-RESGR- !',
                      'INDEX_OF_PARAMETER_SET_-CCP-',
                      'INQUIRY_LOCATION_-INQLOC-',
                        'CALLING_PARTY_MESSAGE_-_GET_CLI_BEFORE_ROUTING_-ASKCLI-',
                        'CALLING_PARTY_MESSAGE_-_GET_CALLING_PARTY_CATEGORY_BEFORE_ROUTING_-ASKCPC-',
                        'CALLING_PARTY_MESSAGE_-_CLI_REQUEST_PROHIBITED_-NOASK-',
                        'CALLING_PARTY_MESSAGE_-_CALL_IS_FROM_OWN_NETWORK_-OWN-',
                        'CALLING_PARTY_MESSAGE_-_CALL_IS_FROM_VOICE_PROCESSING_SYSTEM_-VPS-',
                        'CALLING_PARTY_MESSAGE_-_CLI_SCREENING_-CLIS-',
                        'CALLING_PARTY_MESSAGE_-_CLI_ASKING_-CLIA-',
                        'CALLING_PARTY_MESSAGE_-_SEND_PROGRESS_MESSAGE_BACKWARD_-PROG-',
                        'CALLING_PARTY_MESSAGE_-_USE_NATIONAL_DEFAULT_CLI_-NATCLI-',
                        'CALLING_PARTY_MESSAGE_-_GMSC_T-BCSM_ALLOWED_-GMSC-',
                        'CALLING_PARTY_MESSAGE_-_NO_CALLING_LINE_IDENTITY_CONVERSION_-NCLIC-',
                        'CALLING_PARTY_MESSAGE_-_CLI_SCREENING_FOR_STATISTICS_-CLIT-',
                        'CALLING_PARTY_MESSAGE_-_CALLING_NUMBER_SENDING_FOR_CHARGING_AND_STATISTICS_-CALLNS-',
                        'CALLING_PARTY_MESSAGE_-_EARLY_RAB_ASSIGNMENT_IN_IU_CALLS_-RABIU-',
                        'CALLING_PARTY_MESSAGE_-_LATE_RAB_ASSIGNMENT_IN_SERVICE-GROUP-_CALL_-RABSERV-',
                        'CALLING_PARTY_MESSAGE_-_LATE_RAB_ASSIGNMENT_IN_EMERGENCY_CALLS_-RABER-',
                        'CALLING_PARTY_MESSAGE_-_LONG_PAGING_PREVENTIVE_TIMER_-PREVTMR-',
                        'CALLING_PARTY_MESSAGE_-_CLIR_OVERRIDE_FOR_AON_PSTN_-CLIRAON-',
                        'CALLING_PARTY_MESSAGE_-_ACTIVATE_CONNECTED_LINE_IDENTITY_REQUEST_-ACTCOL-',
                        'CALLING_PARTY_MESSAGE_-_IGNORING_OF_ARR_PARAMETERS_STORING_-IGNOREARR-',
                        'CALLING_PARTY_MESSAGE_-_INCOMING_CALL_CONTROL_-MRESCLI-',
                        'DIGIT_ANALYSIS_TREE_DEFINED_FOR_CLI_FORMATTING_-CLITREE-',
                        'MESSSAGE_PARAMETER_-_EARLY_ACM_-PREACM-',
                        'MESSSAGE_PARAMETER_-_OVERRIDE_ROUTING_CONTROL_INDICATOR_-FIXRCI-',
                        'MESSSAGE_PARAMETER_-_CALL_REROUTING_POINT_-REROU-',
                        'MESSSAGE_PARAMETER_-_ACM_FREE_ALLOWED_-ACMF-',
                        'MESSSAGE_PARAMETER_-_ANSWER_FREE_ALLOWED_-ANMF-',
                        'MESSSAGE_PARAMETER_-_CPG_FREE_ALLOWED_-CPGF-',
                        'MESSSAGE_PARAMETER_-_CALL_FORWARDING_OVERRIDE_-CFO-',
                        'MESSSAGE_PARAMETER_-_CARRIER_IDENTIFICATION_PARAMETER_IS_ALLOWED_-CIPAL-',
                        'MESSSAGE_PARAMETER_-_TRANSIT_NETWORK_SELECTION_ALLOWED_-TNSAL-',
                        'MESSSAGE_PARAMETER_-_NO_ANSWER_MESSAGE_-NOANM-',
                        'MESSSAGE_PARAMETER_-_CHARGE_NUMBER_INDICATOR_-CHRNI-',
                        'MESSSAGE_PARAMETER_-_ORIGINATING_LINE_INFORMATION_-OLI-',
                        'MESSSAGE_PARAMETER_-_ECHO_CANCELLER_INFORMATION_-ECINFO-',
                        'MESSSAGE_PARAMETER_-_CALLED_PARTY_FREE_STATUS_IN_ACM_-CDFREE-',
                        'MESSSAGE_PARAMETER_-_FORCING_IN-BAND_INFO_AVAILABLE_IN_ALERTING_-IBITRUE-',
                        'MESSSAGE_PARAMETER_-_ECHO_CANCELLING_INFORMATION_-RESETEC-',
                        'MESSSAGE_PARAMETER_-_WAITING_FOR_PARALELL_RAB_ASSIGNMENT_COMPLETION_-PARRAB-',
                        'MESSSAGE_PARAMETER_-_REDIRECTION_INFORMATION_IN_ACM_-ACMRINF-',
                        'MESSSAGE_PARAMETER_-_CALL_TRANSFER_FACILITY_IN_CPG_-PCTF-',
                        'MESSSAGE_PARAMETER_-_ORDINARY_RESERVATION_ORDER_-ORDRES-',
                        'MESSSAGE_PARAMETER_-_IGNORE_USER_TO_USER_INFORMATION_FROM_SCP_-IGSCPUUI-',
                        'MESSAGE_PARAMETER--REJNAME-',
                        'MESSAGE_PARAMETER--IAMNAME-',
                        'MESSAGE_PARAMETER--REMBWINF-',
                        'ANNOUNCEMENT_PARAMETER_-_SPECIAL_ANNOUNCEMENT_HANDLING_-SANN-',
                        'CALL_FORWARD_PARAMETER_-_MODIFY_CALL_FORWARDING_COUNTER_-MODCFC-',
                        'CALL_FORWARD_PARAMETER_-_NEW_CALL_FORWARDING_COUNTER_-NEWCFC-',
                        'A_INTERFACE_RADIO_ACCESS_BEARER_ASSIGNMENT_FOR_TDM-ARABTDM-',
                        'A_INTERFACE_RADIO_ACCESS_BEARER_ASSIGNMENT_FOR_IP-ARABIP-',
                        'CONNECTION_PARAMETER_-_CONNECTED_PARTY_NUMBER_FORMAT_-CONNF-',
                        'CONNECTION_PARAMETER_-_CONNECTED_PARTY_NUMBER_PRESENTATION_RESTRICTION_-CONNPR-',
                        'CONNECTION_PARAMETER_-_FORCED_CONNECTION_OF_ECHO_CANCELLER_-FECHO-',
                        'CONNECTION_PARAMETER_-_IN_SIGNALLING_REFERENCE_TO_THE_SCF_-ISVERS-',
                        'CONNECTION_PARAMETER_-_OVERRIDE_ISUP_INDICATOR_-OVISUP-',
                        'CONNECTION_PARAMETER_-_CUG_ISUP_INDICATOR_-CUGISUP-',
                        'CONNECTION_PARAMETER_-_64_KBIT_ISUP_INDICATOR_-ISUP64-',
                        'CONNECTION_PARAMETER_-_SATELLITE_INDICATOR_-SATIND-',
                        'CONNECTION_PARAMETER_-_ADDITIONAL_CONNECTED_LINE_IDENTITY_-ACOL-',
                        'CONNECTION_PARAMETER_-_OMMITTING_CONNECTED_LINE_IDENTITY_-OMITCOL-',
                        'CONNECTION_PARAMETER_-_CONNECTED_PARTY_NUMBER_TYPE_OF_NUMBER_SUPPORT_-TONSUP-',
                        'CONNECTION_PARAMETER_-_ORIGINATING-SIDE_TRIGGER_KEY_-CDBTRIG-',
                        'CONNECTION_PARAMETER_-_WB-AMR_RESTRICTION_-WBAMRRES-',
                        'CONNECTION_PARAMETER_-_BLOCKING_OF_INCOMING_CSD64_CALLS_-BLCSD64-',
                        'CONNECTION_PARAMETER_-_BLOCKING_OF_INCOMING_64KBPS_MULTIMEDIA_CALLS_-BLMM64-',
                        'CONNECTION_PARAMETER-RECEIVED_INCOMPLETE_ISDN_BC_WILL_BE_IGNORED_IN_CASE_OF_3.1KHZ_AUDIO_CALLS_OR_NOT_-IGNAUDIO-',
                        'CONNECTION_PARAMETER-DIALLED_DIGITS_WILL_BE_SENT_INSTEAD_OF_THE_CALLED_PARTY_NUMBER_IN_INITIAL_DP_-DDTOIDP-',
                        'CONNECTION_PARAMETER-NAME_DATABASE_ENQUIRED_FOR_TRUNK_AND_PBX_ORIGINATED_CALLS_OR_NOT_-NAMEENQ-',
                        'CONNECTION_PARAMETER-REMOVE_ISDN_BC_IF_PREANA_PARAMETER_BCRI_IS_SET_-RBCFBCRI-',
                        'CONNECTION_PARAMETER-DACC_SERVICE_HANDLING_ON_ICC_SIDE_-DACCTDM-',
                        'CHARGING_PARAMETER_-_CDR_GENERATION_-CDR-',
                        'CHARGING_PARAMETER_-_HANDOVER_CDR_GENERATION_-HOCDR-',
                        'CHARGING_PARAMETER_-_CHARGING_START_BEFORE_CONNECT-ACT_-CHSTBFAC-',
                        'CHARGING_PARAMETER_-_USAGE_OF_INCOMING_TRUNK_-TRNKUSE-',
                        'CONNECTION_PARAMETER_-_NUMBER_NORMALIZATION_IN_PBX-TRUNK_ORIGINATED_CALLS_-NUMNORM-',
                        'CONNECTION_PARAMETER_-_TRUNK_CODE_OF_THE_INCOMING_CGR_-TRUNKCOD-',
                        'CONNECTION_PARAMETER_-_CALL_HOLD_ANNOUNCEMENT_SUPPRESSION_-CHANNSUP-',
                        'CONNECTION_PARAMETER_-__ICS_CDR_GENERATION-ICSCDR-',
                        'CONNECTION_PARAMETER_-__ICS_TERMINATING_CALL_-ICSTERM-',
                        'CONNECTION_PARAMETER_-_CALL_DURATION_LIMITATION_-CALLDUR-',
                        'CONNECTION_PARAMETER_-_COUNTY_CODE_OF_THE_INCOMING_CGR_-CCODE-',
                        'CONNECTION_PARAMETER_-_INTERNATIONAL_PREFIX_OF_THE_INCOMING_CGR_-INTPRFX-',
                        'CONNECTION_PARAMETER_-_NATIONAL_PREFIX_OF_THE_INCOMING_CGR_-NATPRFX-',
                        'WAIT_FOR_SAM_BEFORE_PREANALYSIS_-WFSAM-']

            NCCP = llaves[2]
            RESGR = llaves[3]
            CCP = llaves[4]
            INQLOC = llaves[5]
            ASKCLI = llaves[6]
            ASKCPC = llaves[7]
            NOASK = llaves[8]
            OWN = llaves[9]
            VPS = llaves[10]
            CLIS = llaves[11]
            CLIA = llaves[12]
            PROG = llaves[13]
            NATCLI = llaves[14]
            GMSC = llaves[15]
            NCLIC = llaves[16]
            CLIT = llaves[17]
            CALLNS = llaves[18]
            RABIU = llaves[19]
            RABSERV = llaves[20]
            RABER = llaves[21]
            PREVTMR = llaves[22]
            CLIRAON = llaves[23]
            ACTCOL = llaves[24]
            IGNOREARR = llaves[25]
            MRESCLI = llaves[26]
            CLITREE = llaves[27]
            PREACM = llaves[28]
            FIXRCI = llaves[29]
            REROU = llaves[30]
            ACMF = llaves[31]
            ANMF = llaves[32]
            CPGF = llaves[33]
            CFO = llaves[34]
            CIPAL = llaves[35]
            TNSAL = llaves[36]
            NOANM = llaves[37]
            CHRNI = llaves[38]
            OLI = llaves[39]
            ECINFO = llaves[40]
            CDFREE = llaves[41]
            IBITRUE = llaves[42]
            RESETEC = llaves[43]
            PARRAB = llaves[44]
            ACMRINF = llaves[45]
            PCTF = llaves[46]
            ORDRES = llaves[47]
            IGSCPUUI = llaves[48]
            REJNAME = llaves[49]
            IAMNAME = llaves[50]
            REMBWINF = llaves[51]
            SANN = llaves[52]
            MODCFC = llaves[53]
            NEWCFC = llaves[54]
            ARABTDM = llaves[55]
            ARABIP = llaves[56]
            CONNF = llaves[57]
            CONNPR = llaves[58]
            FECHO = llaves[59]
            ISVERS = llaves[60]
            OVISUP = llaves[61]
            CUGISUP = llaves[62]
            ISUP64 = llaves[63]
            SATIND = llaves[64]
            ACOL = llaves[65]
            OMITCOL = llaves[66]
            TONSUP = llaves[67]
            CDBTRIG = llaves[68]
            WBAMRRES = llaves[69]
            BLCSD64 = llaves[70]
            BLMM64 = llaves[71]
            IGNAUDIO = llaves[72]
            DDTOIDP = llaves[73]
            NAMEENQ = llaves[74]
            RBCFBCRI = llaves[75]
            DACCTDM = llaves[76]
            CDR = llaves[77]
            HOCDR = llaves[78]
            CHSTBFAC = llaves[79]
            TRNKUSE = llaves[80]
            NUMNORM = llaves[81]
            TRUNKCOD = llaves[82]
            CHANNSUP = llaves[83]
            ICSCDR = llaves[84]
            ICSTERM = llaves[85]
            CALLDUR = llaves[86]
            CCODE = llaves[87]
            INTPRFX = llaves[88]
            NATPRFX = llaves[89]
            WFSAM = llaves[90]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # CPI INTERROGATE PARAMETER SET:
                    # ZCPI:IN:NCCP=MAS:;
                    """
                       CPI: <type of parameter set>:
                       ( (NCCP = <name of parameter set>... | ALL SETS def) |
                       (CCP = <index of parameter set>...| ALL SETS def) );
                    """
                    if str(dataframe[NCCP][index]) != "nan" :
                        mml_command_activate = "ZCPI:IN:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NCCP",valor=dataframe[NCCP][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CCP",valor=dataframe[CCP][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # CPC CREATE INCOMING PARAMETER SET:
                    # ZCPC:MAS:RESGR=2:INQLOC=0::PREACM=N;
                    """
                        CPC:<name of parameter set>:
                        RESGR = <result group for EOS analysis>:
                        [ [INQLOC = <inquiry location>] ]:
                        [ [ASKCLI = <get calling line identity before routing> | N def],
                        [ASKCPC = <get calling party category before routing> | N def],
                        [NOASK = <calling line identity request prohibited> | N def],
                        [OWN = <route is from own network> | N def],
                        [VPS = <call is from voice processing system> | N def],
                        [CLIS = <calling line identity screening> | Y def],
                        [CLIA = <calling line identity asking> | N def],
                        [PROG = <send progress message backwards> | N def],
                        [NATCLI = <use national default CLI> | N def],
                        [GMSC = <GMSS T-BCSM allowed> | N def],
                        [NCLIC = <no calling line identity conversion> | N def] ],
                        [CLIT = <calling line identity screening for statistics> | N def
                        <option>],
                        [CALLNS = <calling number sending for charging and statistics> | N def
                        <option>],
                        [RABIU = <early RAB assignment in IU call> | N def <option>],
                        [RABSERV = <late RAB assignment in service(group) call> | N def <option>],
                        [RABER = <late RAB assignment in emergency call> | N def <option>],
                        [PREVTMR = <long paging preventive timer> | 10 def],
                        [CLIRAON = <CLIR override for AON PSTN> | N def <option>],
                        [ACTCOL = <activate connected line identity request> | N def],
                        [IGNOREARR = <ignoring of ARR parameters storing> | N def <option>],
                        [MRESCLI = <map restricted CLI presentation indicator> | N def],
                        [CLITREE = <digit analysis tree used for CLI formatting> | 0 def
                        <option>],
                        [ARABTDM = <A-interface RAB assignment for TDM> | L def <option>],
                        [ARABIP = <A-interface RAB assignment for IP> | L def <option>],
                        [SKIPACLI = <skip overwriting ACLI with CLI> | N def <option>] ]:

                        [ [PREACM = <early ACM> | N def],
                        [FIXRCI = <override routing control indicator> | F def],
                        [REROU = <call rerouting point> | Y def],
                        [ACMF = <ACM free allowed> | N def],
                        [ANMF = <ANM free allowed> | N def],
                        [CPGF = <CPG free allowed> | N def],
                        [CFO = <call forwarding override> | N def],
                        [CIPAL = <carrier identification parameter is allowed> | N def <option>],
                        [TNSAL = <transit network selection parameter is allowed> | N def
                        <option>],
                        [NOANM = <no ANM> | N def],
                        [CHRNI = <charge number indicator> | N def],
                        [OLI = <originating line information> | POTS def],
                        [ECINFO = <echo canceller information> | N def],
                        [IBITRUE = <forcing in-band info available during alerting> | N def],
                        [CDFREE = <called party free indicator> | N def],
                        [RESETEC = <reset echo cancelling information> | NDEF def],
                        [PARRAB = <waiting for parallel RAB assignment completion> | N def
                        <option>],
                        [ACMRINF = <redirection number and redirection reason in ACM> | 1 def],
                        [PCTF = <preserve call transfer facility in CPG> | N def <option>],
                        [ORDRES = <ordinary reservation order> | N def <option>],
                        [IGSCPUUI = <ignore UUI from SCP> | N def <option>],
                        [REJNAME = <reject name in incoming IAM> | N def <option>],
                        [IAMNAME = <use name characters from incoming IAM> | N def <option>],
                        [NAMEENQ = <enquire name database for trunk and PBX originated calls> | N
                        def
                        <option>],
                        [DACCTDM = <DACC service handling in the transit switch> | REJECT def
                        <option>],
                        [WFSAM = <wait for SAM before preanalysis> | 0 def <option>] ]:
                        [ [SANN = <special announcement handling> | NORM def] ]:
                        [ [MODCFC = <modify call forwarding counter> | N def],
                        [NEWCFC = <new call forwarding counter> | 5 def] ]:
                        [ [CONNF = <connected party number format> | PREFNAT def],
                        [CONNPR = <connected party number presentation restriction> | RESTR def],
                        [FECHO = <forced connection of echo canceller> | N def],
                        [ISVERS = <in signalling reference to the SCF> | 0 def],
                        [OVISUP = <override ISUP indicator> | NO def],
                        [CUGISUP = <CUG ISUP indicator> | NO def],
                        [ISUP64 = <64 kbit ISUP indicator> | NO def],
                        [SATIND = <satellite indicator> | NO def],
                        [ACOL = <additional connected line identity> | Y def <option>],
                        [OMITCOL = <omitting connected line identity> | N def <option>],
                        [TONSUP = <connected party number type of number support> | BOTHTON def
                        <option>],
                        [CDBTRIG = <originating side trigger key> | N def <option>],
                        [WBAMRRES = <wideband AMR restriction> | N def <option>],
                        [BLCSD64 = <blocking of incoming CSD64 calls> | N def <option>],
                        [BLMM64 = <blocking of incoming 64kbps multimedia calls> | N def
                        <option>],
                        [IGNAUDIO = <ignore ISDN BC without LLC and HLC in case of 3.1kHz audio
                        calls> | N def <option>],
                        [NUMNORM = <number normalization in PBX/trunk originated calls> | N def
                        <option>],
                        [TRUNKCOD = <trunk code of the incoming CGR> | # def <option>],
                        [CHANNSUP = <call hold announcement suppression> | N def <option>],
                        [CALLDUR = <call duration limitation> | 0 def <option>],
                        [CCODE = <county code of the incoming CGR> | # def <option>],
                        [INTPRFX = <international prefix of the incoming CGR> | # def <option>],
                        [NATPRFX = <national prefix of the incoming CGR> | # def <option>] ]:
                        [ [CDR = <CDR generation> | Y def],
                        [HOCDR = <HOCDR generation> | N def],
                        [CHSTBFAC = <charging start before Connect_Ack> | D def],
                        [TRNKUSE = indicator of trunk usage> | NOTD def <option>] ];
                    """
                    if str(dataframe[NCCP][index]) != "nan" :
                        # Este comando se implementara como creación y modificacion para evitar tener un comando demasiado grande.
                        mml_command = "ZCPC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NCCP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RESGR",valor=dataframe[RESGR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INQLOC",valor=dataframe[INQLOC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASKCLI",valor=dataframe[ASKCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASKCPC",valor=dataframe[ASKCPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOASK",valor=dataframe[NOASK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OWN",valor=dataframe[OWN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VPS",valor=dataframe[VPS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLIS",valor=dataframe[CLIS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLIA",valor=dataframe[CLIA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROG",valor=dataframe[PROG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NATCLI",valor=dataframe[NATCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GMSC",valor=dataframe[GMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCLIC",valor=dataframe[NCLIC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLIT",valor=dataframe[CLIT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CALLNS",valor=dataframe[CALLNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RABIU",valor=dataframe[RABIU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RABSERV",valor=dataframe[RABSERV][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RABER",valor=dataframe[RABER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PREVTMR",valor=dataframe[PREVTMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLIRAON",valor=dataframe[CLIRAON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACTCOL",valor=dataframe[ACTCOL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IGNOREARR",valor=dataframe[IGNOREARR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MRESCLI",valor=dataframe[MRESCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLITREE",valor=dataframe[CLITREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARABTDM",valor=dataframe[ARABTDM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARABIP",valor=dataframe[ARABIP][index],separador=":::::::;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # CPM MODIFY INCOMING PARAMETER SET:
                    """
                        CPM:
                        (NCCP = <name of parameter set> |
                        CCP = <index of parameter set>):
                        [RESGR = <result group for EOS analysis>]:
                        [INQLOC = <inquiry location>]:

                        [ [ASKCLI = <get calling line identity before routing>],
                        [ASKCPC = <get calling party category before routing>],
                        [NOASK = <calling line identity request prohibited>],
                        [OWN = <route is from own network>],
                        [VPS = <call is from voice processing system>],
                        [CLIS = <calling line identity screening>],
                        [CLIA = <calling line identity asking>],
                        [PROG = <send progress message backwards>],
                        [NATCLI = <use national default CLI>],
                        [GMSC = <GMSS T-BCSM allowed>],
                        [NCLIC = <no calling line identity conversion>],
                        [CLIT = <calling line identity screening for statistics> <option>],
                        [CALLNS = <calling number sending for charging and statistics> <option>],
                        [RABIU = <early RAB assignment in IU call> <option>],
                        [RABSERV = <late RAB assignment in service(group) call> <option>],
                        [RABER = <late RAB assignment in emergency call> <option>],
                        [PREVTMR = <long paging preventive timer>],
                        [CLIRAON = <CLIR override for AON PSTN> <option>],
                        [ACTCOL = <activate connected line identity request>],
                        [IGNOREARR = <ignoring of ARR parameters storing> <option>],
                        [MRESCLI = <map restricted CLI presentation indicator>],
                        [CLITREE = <digit analysis tree used for CLI formatting>],
                        [ARABTDM = <A-interface RAB assignment for TDM> <option>],
                        [ARABIP = <A-interface RAB assignment for IP> <option>],
                        [SKIPACLI = <skip overwriting ACLI with CLI> <option>] ]:

                        [ [PREACM = <early ACM>],
                        [FIXRCI = <override routing control indicator>],
                        [REROU = <call rerouting point>],
                        [ACMF = <ACM free allowed>],
                        [ANMF = <ANM free allowed>],
                        [CPGF = <CPG free allowed>],
                        [CFO = <call forwarding override>],
                        [CIPAL = <carrier identification parameter is allowed> <option>],
                        [TNSAL = <transit network selection parameter is allowed> <option>],
                        [NOANM = <no ANM>],
                        [CHRNI = <charge number indicator>],
                        [OLI = <originating line information>],
                        [ECINFO = <echo canceller information>],
                        [IBITRUE = <forcing in-band info available during alerting>],
                        [CDFREE = <called party free indicator>],
                        [PARRAB = <waiting for parallel RAB assignment completion>],
                        [ACMRINF = <redirection number and redirection reason in ACM>],
                        [PCTF = <preserve call transfer facility in CPG> <option>],
                        [ORDRES = <ordinary reservation order> <option>],
                        [IGSCPUUI = <ignore UUI from SCP> <option>]],
                        [RESETEC = <reset echo cancelling information>],
                        [REJNAME = <reject name in incoming IAM> <option>],
                        [IAMNAME = <use name characters from incoming IAM> <option>],
                        [NAMEENQ = <enquire name database for trunk and PBX originated calls> <option>],
                        [DACCTDM = <DACC service handling in the transit switch> <option>],
                        [WFSAM = <wait for SAM before preanalysis > <option>] ]:

                        [ [SANN = <special announcement handling> ]:
                        [ [MODCFC = <modify call forwarding counter>],
                        [NEWCFC = <new call forwarding counter>] ]:
                        [ [CONNF = <connected party number format>],
                        [CONNPR = <connected party number presentation restriction>],
                        [FECHO = <forced connection of echo canceller>],
                        [ISVERS = <in signalling reference to the SCF>],
                        [OVISUP = <override ISUP indicator>],
                        [CUGISUP = <CUG ISUP indicator>],
                        [ISUP64 = <64 kbit ISUP indicator>],
                        [SATIND = <satellite indicator>],
                        [ACOL = <additional connected line identity> <option>],
                        [OMITCOL = <omitting connected line identity> <option>],
                        [TONSUP = <connected party number type of number support> <option>],
                        [CDBTRIG = <originating side trigger key> <option>],
                        [WBAMRRES = <wideband AMR restriction> <option>],
                        [BLCSD64 = <blocking of incoming CSD64 calls> <option>],
                        [BLMM64 = <blocking of incoming 64kbps multimedia calls> <option>],
                        [IGNAUDIO = <ignore ISDN BC without LLC and HLC in case of 3.1kHz audio calls> <option>],
                        [NUMNORM = <number normalization in PBX/trunk originated calls> <option>],
                        [TRUNKCOD = <trunk code of the incoming CGR> <option>],
                        [CHANNSUP = <call hold announcement suppression> <option>],
                        [CALLDUR = <call duration limitation> <option> ],
                        [CCODE = <county code of the incoming CGR> <option>],
                        [INTPRFX = <international prefix of the incoming CGR> <option>],
                        [NATPRFX = <national prefix of the incoming CGR> <option>] ]:
                        [ [CDR = <CDR generation>],
                        [HOCDR = <HOCDR generation>],
                        [CHSTBFAC = <charging start before Connect_Ack>],
                        [TRNKUSE = <indicator of trunk usage> <option>] ];
                    """
                    if str(dataframe[NCCP][index]) != "nan" :
                        mml_command_update = "ZCPM:"
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NCCP",valor=dataframe[NCCP][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="RESGR",valor=dataframe[RESGR][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="INQLOC",valor=dataframe[INQLOC][index],separador="::", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="PREACM",valor=dataframe[PREACM][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="FIXRCI",valor=dataframe[FIXRCI][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="REROU",valor=dataframe[REROU][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ACMF",valor=dataframe[ACMF][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ANMF",valor=dataframe[ANMF][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CPGF",valor=dataframe[CPGF][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CFO",valor=dataframe[CFO][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CIPAL",valor=dataframe[CIPAL][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="TNSAL",valor=dataframe[TNSAL][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NOANM",valor=dataframe[NOANM][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CHRNI",valor=dataframe[CHRNI][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="OLI",valor=dataframe[OLI][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ECINFO",valor=dataframe[ECINFO][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="IBITRUE",valor=dataframe[IBITRUE][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CDFREE",valor=dataframe[CDFREE][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="RESETEC",valor=dataframe[RESETEC][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="PARRAB",valor=dataframe[PARRAB][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ACMRINF",valor=dataframe[ACMRINF][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="PCTF",valor=dataframe[PCTF][index],separador=", ", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ORDRES",valor=dataframe[ORDRES][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="IGSCPUUI",valor=dataframe[IGSCPUUI][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="REJNAME",valor=dataframe[REJNAME][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="IAMNAME",valor=dataframe[IAMNAME][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NAMEENQ",valor=dataframe[NAMEENQ][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="DACCTDM",valor=dataframe[DACCTDM][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="WFSAM",valor=dataframe[WFSAM][index],separador="::::::;", comillas="")
                        mml.append(mml_command_update)
                        cont+=1

                    # CPM MODIFY INCOMING PARAMETER SET:
                    """
                        CPM:
                        (NCCP = <name of parameter set> |
                        CCP = <index of parameter set>):
                        [RESGR = <result group for EOS analysis>]:
                        [INQLOC = <inquiry location>]:
                        [ [ASKCLI = <get calling line identity before routing>],
                        [ASKCPC = <get calling party category before routing>],
                        [NOASK = <calling line identity request prohibited>],
                        [OWN = <route is from own network>],
                        [VPS = <call is from voice processing system>],
                        [CLIS = <calling line identity screening>],
                        [CLIA = <calling line identity asking>],
                        [PROG = <send progress message backwards>],
                        [NATCLI = <use national default CLI>],
                        [GMSC = <GMSS T-BCSM allowed>],
                        [NCLIC = <no calling line identity conversion>],
                        [CLIT = <calling line identity screening for statistics> <option>],
                        [CALLNS = <calling number sending for charging and statistics> <option>],
                        [RABIU = <early RAB assignment in IU call> <option>],
                        [RABSERV = <late RAB assignment in service(group) call> <option>],
                        [RABER = <late RAB assignment in emergency call> <option>],
                        [PREVTMR = <long paging preventive timer>],
                        [CLIRAON = <CLIR override for AON PSTN> <option>],
                        [ACTCOL = <activate connected line identity request>],
                        [IGNOREARR = <ignoring of ARR parameters storing> <option>],
                        [MRESCLI = <map restricted CLI presentation indicator>],
                        [CLITREE = <digit analysis tree used for CLI formatting>],
                        [ARABTDM = <A-interface RAB assignment for TDM> <option>],
                        [ARABIP = <A-interface RAB assignment for IP> <option>],
                        [SKIPACLI = <skip overwriting ACLI with CLI> <option>] ]:

                        [ [PREACM = <early ACM>],
                        [FIXRCI = <override routing control indicator>],
                        [REROU = <call rerouting point>],
                        [ACMF = <ACM free allowed>],
                        [ANMF = <ANM free allowed>],
                        [CPGF = <CPG free allowed>],
                        [CFO = <call forwarding override>],
                        [CIPAL = <carrier identification parameter is allowed> <option>],
                        [TNSAL = <transit network selection parameter is allowed> <option>],
                        [NOANM = <no ANM>],
                        [CHRNI = <charge number indicator>],
                        [OLI = <originating line information>],
                        [ECINFO = <echo canceller information>],
                        [IBITRUE = <forcing in-band info available during alerting>],
                        [CDFREE = <called party free indicator>],
                        [PARRAB = <waiting for parallel RAB assignment completion>],
                        [ACMRINF = <redirection number and redirection reason in ACM>],
                        [PCTF = <preserve call transfer facility in CPG> <option>],
                        [ORDRES = <ordinary reservation order> <option>],
                        [IGSCPUUI = <ignore UUI from SCP> <option>]],
                        [RESETEC = <reset echo cancelling information>],
                        [REJNAME = <reject name in incoming IAM> <option>],
                        [IAMNAME = <use name characters from incoming IAM> <option>],
                        [NAMEENQ = <enquire name database for trunk and PBX originated calls> <option>],
                        [DACCTDM = <DACC service handling in the transit switch> <option>],
                        [WFSAM = <wait for SAM before preanalysis > <option>] ]:

                        [ [SANN = <special announcement handling> ]:
                        [ [MODCFC = <modify call forwarding counter>],
                        [NEWCFC = <new call forwarding counter>] ]:
                        [ [CONNF = <connected party number format>],
                        [CONNPR = <connected party number presentation restriction>],
                        [FECHO = <forced connection of echo canceller>],
                        [ISVERS = <in signalling reference to the SCF>],
                        [OVISUP = <override ISUP indicator>],
                        [CUGISUP = <CUG ISUP indicator>],
                        [ISUP64 = <64 kbit ISUP indicator>],
                        [SATIND = <satellite indicator>],
                        [ACOL = <additional connected line identity> <option>],
                        [OMITCOL = <omitting connected line identity> <option>],
                        [TONSUP = <connected party number type of number support> <option>],
                        [CDBTRIG = <originating side trigger key> <option>],
                        [WBAMRRES = <wideband AMR restriction> <option>],
                        [BLCSD64 = <blocking of incoming CSD64 calls> <option>],
                        [BLMM64 = <blocking of incoming 64kbps multimedia calls> <option>],
                        [IGNAUDIO = <ignore ISDN BC without LLC and HLC in case of 3.1kHz audio calls> <option>],
                        [NUMNORM = <number normalization in PBX/trunk originated calls> <option>],
                        [TRUNKCOD = <trunk code of the incoming CGR> <option>],
                        [CHANNSUP = <call hold announcement suppression> <option>],
                        [CALLDUR = <call duration limitation> <option> ],
                        [CCODE = <county code of the incoming CGR> <option>],
                        [INTPRFX = <international prefix of the incoming CGR> <option>],
                        [NATPRFX = <national prefix of the incoming CGR> <option>] ]:
                        [ [CDR = <CDR generation>],
                        [HOCDR = <HOCDR generation>],
                        [CHSTBFAC = <charging start before Connect_Ack>],
                        [TRNKUSE = <indicator of trunk usage> <option>] ];
                    """
                    if str(dataframe[NCCP][index]) != "nan" :
                        mml_command_update = "ZCPM:"
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NCCP",valor=dataframe[NCCP][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="RESGR",valor=dataframe[RESGR][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="INQLOC",valor=dataframe[INQLOC][index],separador=":::", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="SANN",valor=dataframe[SANN][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="MODCFC",valor=dataframe[MODCFC][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NEWCFC",valor=dataframe[NEWCFC][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CONNF",valor=dataframe[CONNF][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CONNPR",valor=dataframe[CONNPR][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="FECHO",valor=dataframe[FECHO][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ISVERS",valor=dataframe[ISVERS][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="OVISUP",valor=dataframe[OVISUP][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CUGISUP",valor=dataframe[CUGISUP][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ISUP64",valor=dataframe[ISUP64][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="SATIND",valor=dataframe[SATIND][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="ACOL",valor=dataframe[ACOL][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="OMITCOL",valor=dataframe[OMITCOL][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="TONSUP",valor=dataframe[TONSUP][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CDBTRIG",valor=dataframe[CDBTRIG][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="WBAMRRES",valor=dataframe[WBAMRRES][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="BLCSD64",valor=dataframe[BLCSD64][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="BLMM64",valor=dataframe[BLMM64][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="IGNAUDIO",valor=dataframe[IGNAUDIO][index],separador=", ", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NUMNORM",valor=dataframe[NUMNORM][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="TRUNKCOD",valor=dataframe[TRUNKCOD][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CHANNSUP",valor=dataframe[CHANNSUP][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CALLDUR",valor=dataframe[CALLDUR][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CCODE",valor=dataframe[CCODE][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="INTPRFX",valor=dataframe[INTPRFX][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="NATPRFX",valor=dataframe[NATPRFX][index],separador=":", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CDR",valor=dataframe[CDR][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="HOCDR",valor=dataframe[HOCDR][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="CHSTBFAC",valor=dataframe[CHSTBFAC][index],separador=",", comillas="")
                        mml_command_update = Core.formar_mml(mml_command_update, parametro="TRNKUSE",valor=dataframe[TRNKUSE][index],separador="; ", comillas="")
                        mml.append(mml_command_update)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'isup_screening_mask':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # OF - ISUP Screening Mask Handling
            # OFI INTERROGATE LINE SIGNALLING INFORMATION:  ZOFI:LSI=IU064:;
            # OFJ INTERROGATE MESSAGE SETTINGS:             ZOFJ:IU064,SAM:;
            # OFK INTERROGATE PARAMETER SETTINGS:           ZOFK:IU064,ACM,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN70378432","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'LINE_SIGNALLING_INDEX !',    'CDPN_MAXIMUM_LENGTH', 'ST-MARK_USAGE', 'OVERDECADIC_DIGIT_A',
                      'OVERDECADIC_DIGIT_B', 'OVERDECADIC_DIGIT_C', 'OVERDECADIC_DIGIT_D',    'OVERDECADIC_DIGIT_E', 'PARAMETER_SUPPORT_VALUE !', 'MESSAGE_TYPE !',
                      'PARAMETER_COMPATIBILITY_INFORMATION_VALUE !',   'PROPERTY_IDENTIFICATION', 'PARAMETER_IDENTIFIER !',   'MESSAGE_SUPPORT_VALUE !', 'RECORD_TYPE !',
                      'MESSAGE_COMPATIBILITY_INFORMATION_VALUE !']

            LSI = llaves[2]
            CDPN_MAXIMUM_LENGTH= llaves[3]
            ST = llaves[4]
            OVERDECADIC_DIGIT_A= llaves[5]
            OVERDECADIC_DIGIT_B= llaves[6]
            OVERDECADIC_DIGIT_C= llaves[7]
            OVERDECADIC_DIGIT_D= llaves[8]
            OVERDECADIC_DIGIT_E= llaves[9]
            PSV= llaves[10]
            MT= llaves[11]
            PARAMETER_COMPATIBILITY_INFORMATION_VALUE = llaves[12]
            PROPERTY_IDENTIFICATION= llaves[13]
            PI= llaves[14]
            MESSAGE_SUPPORT_VALUE= llaves[15]
            RECORD_TYPE = llaves[16]
            MESSAGE_COMPATIBILITY_INFORMATION_VALUE = llaves[17]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # OFI INTERROGATE LINE SIGNALLING INFORMATION:
                    # ZOFI:LSI=IU064:;
                    """
                        OFI: LSI = <line signaling index> <option>,
                        VER = <isup version> <option>;
                    """
                    if str(dataframe[LSI][index]) != "nan" and str( dataframe[MT][index] ) =='nan' :
                        mml_command = "ZOFI:"
                        mml_command = Core.formar_mml(mml_command, parametro="LSI",valor=dataframe[LSI][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OFJ INTERROGATE MESSAGE SETTINGS:
                    # ZOFJ:IU064,SAM:;
                    """
                        OFJ: <line signaling index>,
                        <message type> <option>;
                    """
                    if str( dataframe[MT][index] ) != "nan" and str( dataframe[PI][index] ) =='nan' :
                        mml_command = "ZOFJ:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MT][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OFK INTERROGATE PARAMETER SETTINGS:
                    # ZOFK:IU064,ACM,:;
                    """
                        OFK: <line signaling index>,
                        <message type>,
                        <parameter identifier> <option>;
                    """
                    if str( dataframe[MT][index] ) != "nan" and str( dataframe[PSV][index] ) !='nan' :
                        mml_command = "ZOFK:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PI][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1


                    # OFC CREATE USER-ADDED PARAMETER
                    """
                        OFC: <line signaling index>,
                        <message type>:
                        <parameter identifier>;
                    """
                    if str( dataframe[MT][index] ) != "nan" and str( dataframe[PI][index] ) !='nan' :
                        mml_command = "ZOFC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PI][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OFE CREATE MESSAGE RECORD
                    """
                        OFE: ( [ MSUP: <line signaling index>,  <message type>:     MSUP = <message support value>] |
                        [ MCOM:   <line signaling index>,   <message type>:
                        MCOM = <message compatibility information value> ] );
                    """
                    if str( dataframe[MT][index] ) != "nan" and str( dataframe[RECORD_TYPE][index] ) =='MSUP' :
                        mml_command = "ZOFE:MSUP:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MSUP",valor=dataframe[RECORD_TYPE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1
                    if str( dataframe[MT][index] ) != "nan" and str( dataframe[RECORD_TYPE][index] ) =='MCOM' :
                        mml_command = "ZOFE:MSUP:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCOM",valor=dataframe[RECORD_TYPE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CREATE" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate , "REVISAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'licence_and_feature_handling':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # W7 - Licence and Feature Handling
            # W7I INTERROGATE LICENCE OR FEATURE INFORMATION:
            #  ZW7I:LIC,FULL:LIC=CMSSLK0300006057;
            #  ZW7I:FEA,FULL:FEA=468,;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN0491791","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'LICENCE-FEATURE_NAME',
                      'LICENCE_FILE_NAME-S-', 'LICENCE_CODE-S-_-LIC--LICENCE_CODE-S-',
                      'FEATURE_CODE-S-_-FEA-', 'INITIAL_STATE_-_STATE !',
                      'WARNING_PERIOD_LENGTH', 'FEATURE_CAPACITY']

            LICENCE_FEATURE_NAME = llaves[2]
            LICENCE_FILE_NAME = llaves[3]
            LICENCE_CODE = llaves[4]
            FEA = llaves[5]
            INITIAL_STATE = llaves[6]
            WARNING_PERIOD_LENGTH = llaves[7]
            FEATURE_CAPACITY = llaves[8]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # W7I INTERROGATE LICENCE OR FEATURE INFORMATION:
                    # ZW7I:LIC,FULL:LIC=CMSSLK0300006057;
                    """
                        W7I:<object>,<format>:
                        [LIC=<licence code(s)> |
                        FEA=<feature code(s)> |
                        LFNAME=<licence file name> |
                        SERIAL=<serial number> |
                        ORDID=<order identifier(s)> |
                        STATE=<licence state> |
                        FSTATE=<feature state> |
                        EXP=<licence expiration date limits> |
                        START=<licence start date limits> ];
                    """
                    if str(dataframe[LICENCE_CODE][index]) != "nan"  :
                        mml_command = "ZW7I:LIC,FULL:"
                        mml_command = Core.formar_mml(mml_command, parametro="LIC",valor=dataframe[LICENCE_CODE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # W7I INTERROGATE LICENCE OR FEATURE INFORMATION:
                    # # ZW7I:FEA,FULL:FEA=468,;
                    """
                        W7I:<object>,<format>:
                        [LIC=<licence code(s)> |
                        FEA=<feature code(s)> |
                        LFNAME=<licence file name> |
                        SERIAL=<serial number> |
                        ORDID=<order identifier(s)> |
                        STATE=<licence state> |
                        FSTATE=<feature state> |
                        EXP=<licence expiration date limits> |
                        START=<licence start date limits> ];
                    """
                    if str( dataframe[FEA][index] ) != "nan"  :
                        mml_command = "ZW7I:FEA,FULL:"
                        mml_command = Core.formar_mml(mml_command, parametro="FEA",valor=dataframe[FEA][index],separador=",;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, accion= "REVISAR")
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'number_modif_formating_set':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # CL - Calling Line Identity Handling
            # CLO OUTPUT CDPN FORMATTING SET:  ZCLO:NCDSET=DEFAULT:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9835186","green"))

            llaves = ["a", "b"  ]

            LICENCE_CODE = llaves[0]
            FEA          = llaves[1]
            cont=0

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_CDPN_FORMATING_SET_-NCDSET- !',
                      'NUMBER_OF_CDPN_FORMATING_SET_-CDSET-',
                      'START_POINT_OF_REMOVED_DIGITS_-SRD-', 'NUMBER_OF_REMOVED_DIGITS_-NRD-',
                      'START_POINT_OF_ADDED_DIGITS_-SAD-',
                      'SOURCE_OF_DIGITS_TO_BE_ADDED_-SDIG-',
                      'START_POINT_OF_SOURCE_DIGITS_-SADS-', 'NUMBER_OF_SOURCE_DIGITS_-NADS-',
                      'PREFIX_TO_BE_ADDED_-PREFIX-', 'TYPE_OF_NUMBER_-TON-',
                      'NUMBERING_PLAN_-NPI-', 'DIGITS_FOR_STATISTICS_-DST-',
                      'SENT_AS_ADDITIONAL_-ACDN-']


            NCDSET = llaves[2]
            CDSET = llaves[3]
            SRD = llaves[4]
            NRD = llaves[5]
            SAD = llaves[6]
            SDIG = llaves[7]
            SADS = llaves[8]
            NADS = llaves[9]
            PREFIX = llaves[10]
            TON = llaves[11]
            NPI = llaves[12]
            DST = llaves[13]
            ACDN = llaves[14]

            if accion == "CREATE":
                mml = ['ZCLO:NCDSET=DEFAULT:;']
                mml_activate = []

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, accion=accion )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'outgoing_call_control_parameter':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                  CP - Call Control Parameters Handling
            # CPI INTERROGATE PARAMETER SET:        ZCPI:OUT:NCCP=PAD;
            # CPJ CREATE OUTGOING PARAMETER SET:    ZCPJ:PAD:IIDCLI=Y,:::FT9IND=N,FTCIND=N::CDR=Y,HOCDR=N::;
            # CPF MODIFY OUTGOING PARAMETER SET:
            # ZCPF:NCCP=PAD:IIDCLI=Y,RICLI=N,LONGCLI=N,NOCLI=N,CLI=Y,NATCLI=N,MAXCLI=32,MSCCLI=N,SART=N,SBRN=N,MCU=ROC,IGNOREARR=N,SWAPCLI=OFF,:FECHO=N,ISVERS=0,SIPCF=N,:OPCX=N,VPS=N,INEMO=N,MMLINMCF=MCFFS,SEECLIR=Y,EMER=N,:::::;
            # ZCPF:NCCP=PAD::::ACMF=N,ANMF=N,CPGF=N,FIXRCI=F,FT9IND=N,FTCIND=N,ECINFO=N,SENDMLPP=N,CWOCOT=N,COTSUPP=NDEF,RESETEC=NDEF,NOTONCLI=NDEF,SAMUNSUP=NDEF,SNDLCINF=NDEF,::CDR=Y,HOCDR=N,::;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985605","green"))

            llaves = [  'Unnamed: 0',
                        'ACTION $',
                        'NAME_OF_PARAMETER_SET_-NCCP- !',
                        'INDEX_OF_PARAMETER_SET_-CCP-',
                        'CALLING_PARTY_-_SET_INCOMPLETE_INDICATOR_WITH_DEFAULT_CLI_-IIDCLI-',
                        'CALLING_PARTY_-_REMOVE_INCOMPLETE_CALLING_LINE_IDENTITY_-RICLI-',
                        'CALLING_PARTY_-_TOO_LONG_CLI_HANDLING_-LONGCLI-',
                        'CALLING_PARTY_-_CALLING_LINE_IDENTITY_SENDING_RESTRICTION_-NOCLI-',
                        'CALLING_PARTY_-_CALLING_LINE_IDENTITY_SENDING_-CLI-',
                        'CALLING_PARTY_-_RESTRICTION_OF_UNIDENTIFIED_CALLS_-RUC-',
                        'CALLING_PARTY_-_USE_NATIONAL_DEFAULT_CLI_-NATCLI-',
                        'CALLING_PARTY_-_MAXIMUM_LENGTH_OF_CALLING_LINE_IDENTITY_-MAXCLI-',
                        'CALLING_PARTY_-_MSC_DEFAULT_CLI_PRESENTATION_-MSCCLI-',
                        'CALLING_PARTY_-_USE_OF_SUBSCRIBER_A_ROAMING_STATUS_IN_CONVERT_-SART-',
                        'CALLING_PARTY_-_SET_SUBSCRIBER_B_NUMBER_TO_CLI_WHEN_B_ROAMING_ABROAD_-SBRN-',
                        'CALLING_PARTY_-_MAP_CLI_USAGE_-MCU-',
                        'CALLING_PARTY_-_IGNORING_OF_ARR_PARAMETERS_STORING_-IGNOREARR-',
                        'CALLING_PARTY_-_SWAPPING_CLI_TO_CALLED_NUMBER_-SWAPCLI-',
                        'CALLING_PARTY_-_NAME_OF_CLISET_IN_CALL_FORWARDING_-CLISETCF-',
                        'CALLING_PARTY_-_AREA_BASED_CLI_FORMATTING_-ABCLIF-',
                        'CALLING_PARTY_-_LENGTH_BASED_CLI_-LENCLI-',
                        'CALLING_PARTY_-_ADDITIONAL_CALLING_PARTY_NUMBER_HANDLING_-ACPNCLI-',
                        'EXACT_CALLING_PARTY_CATEGORY_SELECTOR_-EXACTSEL-',
                        'DELETE_CALLING_LINE_RELATED_DATA_IN_IAM_-CLDATDEL-',
                        'CONNECTION_-_FORCED_CONNECTION_OF_ECHO_CANCELLER_-FECHO-',
                        'CONNECTION_-_IN_SIGNALLING_REFERENCE_TO_THE_SCF_-ISVERS-',
                        'CONNECTION_-_ITC_MODIFICATION_TO_UDI_-ITCMOD-',
                        'CONNECTION_-_ISUP_HOP_COUNTER_-IHOPC-',
                        'CONNECTION_-_CALL_FORWARDING_FOR_TRUNK_SIP_-SIPCF-',
                        'CONNECTION_-_WB-AMR_RESTRICTION_-WBAMRRES-',
                        'CALLING_PARTY_-_BLOCKING_OF_OUTGOING_CSD64_CALLS_-BLCSD64-',
                        'CALLING_PARTY_-_BLOCKING_OF_OUTGOING_64KBPS_MULTIMEDIA_CALLS_-BLMM64-',
                        'CONNECTION-OMIT_OCTETS_5A-5D_FROM_BC_INFO_IF_PROTOCOL_IS_NOT_V110_-OMIT5AD-',
                        'CONNECTION-DATABASE_IS_ENQUIRED_FOR_TRUNK_TERMINATED_CALLS_OR_NOT_-NAMEENQ-',
                        'CALL_HOLD_ANNOUNCEMENT_SUPPRESSION_-CHANNSUP-',
                        'NUMBER_NORMALIZATION_IN_PBX-TRUNK_TERMINATED_CALLS_-NUMNORM-',
                        'TRUNK_CODE_OF_THE_OUTGOING_CGR_-TRUNKCOD-',
                        'COUNTY_CODE_OF_THE_OUTGOING_CGR_-CCODE-',
                        'INTERNATIONAL_PREFIX_OF_THE_OUTGOING_CGR_-INTPRFX-',
                        'NATIONAL_PREFIX_OF_THE_OUTGOING_-NATPRFX-',
                        'CALLED_PARTY_-_ROUTE_IS_TO_OPERATOR_CENTREX_-OPCX-',
                        'CALLED_PARTY_-_ROUTE_IS_TO_VOICE_PROCESSING_SYSTEM_-VPS-',
                        'CALLED_PARTY_-_ADD_EMO_IN_CATEGORY_KEY_-INEMO-',
                        'CALLED_PARTY_-_MULTIPLE_CALL_FORWARDING_-MMLINMCF-',
                        'CALLED_PARTY_-_CLIR_INDICATION_-SEECLIR-',
                        'CALLED_PARTY_-_STARTING_POINT_OF_OICK-TICK_-SPICK-',
                        'CALLED_PARTY_-_EMERGENCY_INDICATION_-EMER-',
                        'SCREEN_THE_CONNECTED_LINE_-SCRECOL-',
                        'CALLED_PARTY_-_NAME_OF_OCD_FORMATTING_SET_IN_CALL_FORWARDING_-OCDSETCF-',
                        'CALLED_PARTY_-_NAME_OF_RDN_FORMATTING_SET_IN_CALL_FORWARDING_-RDNSETCF-',
                        'CALLED_PARTY_-_NUMBER_ORDER_IN_CALLED_NUMBER_SENT_IN_IAM_-NUMORD-',
                        'CALLED_PARTY_-_CALLED_PARTY_NUMBER_FORMATTING_SET_INDEX_-CDMOIND-',
                        'MESSAGE_-_ACM_FREE_ALLOWED_-ACMF-',
                        'MESSAGE_-_ANSWER_FREE_ALLOWED_-ANMF-',
                        'MESSAGE_-_CPG_FREE_ALLOWED_-CPGF-',
                        'MESSAGE_-_OVERRIDE_ROUTING_CONTROL_INDICATOR_-FIXRCI-',
                        'MESSAGE_-_FORWARD_T9_INDICATOR_-FT9IND-',
                        'MESSAGE_-_FORWARD_THROUGH-CONNECTION_INDICATOR_-FTCIND-',
                        'MESSAGE_-_SEND_SUBSCRIBER_PROFILE_-SENDSP-',
                        'MESSAGE_-_ECHO_CANCELLOR_INFORMATION_-ECINFO-',
                        'MESSAGE_-_NUMBER_OF_IMSI_DIGITS_ADDED_TO_CD_NUMBER_IN_IAM_-IAMIMSI-',
                        'MESSAGE_-_SENDING_OF_MLPP_INFORMATION_-SENDMLPP-',
                        'MESSAGE_-_SCP_ALLOCATED_ESRK_TRANSFERRED_IN_GDP_-ESRKGDP-',
                        'MESSAGE_-_JIP_TRANSFERRED_IN_IAM_-JIP-',
                        'MESSAGE_-_RESTRICTED_PARAMETER_IN_IAM_-RIAMPAR-',
                        'MESSAGE_-_CONTINUE_WITHOUT_CONTINUITY_MESSAGE_-CWOCOT-',
                        'MESSAGE_-_TRUNCATE_LOCATION_NUMBER_-TLN-',
                        'MESSAGE_-_CALL_TRANSFER_FACILITY_IN_CPG_-PCTF-',
                        'MESSAGE_-_CONTINUITY_SUPPORT_-COTSUPP-',
                        'REVERSED_RESERATION_ORDER_-REVRES-',
                        'PARALLEL_TCH_ASSIGNMENT_-PARTCH-',
                        'IGNORE_UUI_FROM_SCP_-IGSCPUUI-',
                        'RESET_ECHO_CANCELLING_INFORMATION_-RESETEC-',
                        'NO_TON_IN_CLI_-NOTONCLI-',
                        'SAM_UNSUPPORTED_-SAMUNSUP-',
                        'MESSAGE-CALLING_NAME_IN_OUTGOING_IAM_IS_REMOVED_OR_NOT_-REMNAME-',
                        'MESSAGE-TRUNCATE_LONG_NAMES_-TRUNCNAM-',
                        'MESAGE-USE_DEFAULT_NAMES_-DEFNAME-',
                        'NENA_ISUP_PARAMETER_OPTION_-NENAISUP-',
                        'MESSAGE-PROPAGATION_DELAY_ON_ROUTE_-PRGDELAY-',
                        'RDN_PRESENTATION_-RDNPRES-',
                        '_OCN_PRESENTATION_-OCNPRES-',
                        '_MAP_CALLED_PARTY_STATUS_INDICATOR_VALUE_OF_ACM_OR_CPG_-CDPS-',
                        '_CHANGE_CALLING_NAME_PRESENTATION_TO_ALLOWED_-CNAPALW-',
                        'EQUAL_ACCESS_-_SENDING_OF_TNS_-SENDTNS-',
                        'EQUAL_ACCESS_-_FORMAT_OF_TNS_-FORTNS-',
                        'EQUAL_ACCESS_-_SENDING_OF_CIP_-SENDCIP-',
                        'EQUAL_ACCESS_-_FORMAT_OF_CIP_-FORCIP-',
                        'EQUAL_ACCESS_-_ANI_MODE_-ANIMODE-',
                        'EQUAL_ACCESS_-_ANI-CLI_RELATION_-ANICLI-',
                        'EQUAL_ACCESS_-SENDBNUM',
                        'EQUAL_ACCESS-_DACCALWD',
                        'SEND_LOCATION_INFO_-SNDLCINF-',
                        'CHARGING_-_CDR_GENERATION_-CDR-',
                        'CHARGING_-_HANDOVER_CDR_GENERATION_-HOCDR-',
                        'CHARGING_-_CHARGED_SUBSCRIBER_-CDBSUB-',
                        'USAGE_OF_OUTGONING_TRUNK_-TRNKUSE-',
                        'PREVENT_OF_SENDING_THE_NPFI_-PREVNPFI-']

            NCCP = llaves[2]
            CCP = llaves[3]
            IIDCLI = llaves[4]
            RICLI = llaves[5]
            LONGCLI = llaves[6]
            NOCLI = llaves[7]
            CLI = llaves[8]
            RUC = llaves[9]
            NATCLI = llaves[10]
            MAXCLI = llaves[11]
            MSCCLI = llaves[12]
            SART = llaves[13]
            SBRN = llaves[14]
            MCU = llaves[15]
            IGNOREARR = llaves[16]
            SWAPCLI = llaves[17]
            CLISETCF = llaves[18]
            ABCLIF = llaves[19]
            LENCLI = llaves[20]
            ACPNCLI = llaves[21]
            EXACTSEL = llaves[22]
            CLDATDEL = llaves[23]
            FECHO = llaves[24]
            ISVERS = llaves[25]
            ITCMOD = llaves[26]
            IHOPC = llaves[27]
            SIPCF = llaves[28]
            WBAMRRES = llaves[29]
            BLCSD64 = llaves[30]
            BLMM64 = llaves[31]
            OMIT5AD = llaves[32]
            NAMEENQ = llaves[33]
            CHANNSUP = llaves[34]
            NUMNORM = llaves[35]
            TRUNKCOD = llaves[36]
            CCODE = llaves[37]
            INTPRFX = llaves[38]
            NATPRFX = llaves[39]
            OPCX = llaves[40]
            VPS = llaves[41]
            INEMO = llaves[42]
            MMLINMCF = llaves[43]
            SEECLIR = llaves[44]
            SPICK = llaves[45]
            EMER = llaves[46]
            SCRECOL = llaves[47]
            OCDSETCF = llaves[48]
            RDNSETCF = llaves[49]
            NUMORD = llaves[50]
            CDMOIND = llaves[51]
            ACMF = llaves[52]
            ANMF = llaves[53]
            CPGF = llaves[54]
            FIXRCI = llaves[55]
            FT9IND = llaves[56]
            FTCIND = llaves[57]
            SENDSP = llaves[58]
            ECINFO = llaves[59]
            IAMIMSI = llaves[60]
            SENDMLPP = llaves[61]
            ESRKGDP = llaves[62]
            JIP = llaves[63]
            RIAMPAR = llaves[64]
            CWOCOT = llaves[65]
            TLN = llaves[66]
            PCTF = llaves[67]
            COTSUPP = llaves[68]
            REVRES = llaves[69]
            PARTCH = llaves[70]
            IGSCPUUI = llaves[71]
            RESETEC = llaves[72]
            NOTONCLI = llaves[73]
            SAMUNSUP = llaves[74]
            REMNAME = llaves[75]
            TRUNCNAM = llaves[76]
            DEFNAME = llaves[77]
            NENAISUP = llaves[78]
            PRGDELAY = llaves[79]
            RDNPRES = llaves[80]
            OCNPRES = llaves[81]
            CDPS = llaves[82]
            CNAPALW = llaves[83]
            SENDTNS = llaves[84]
            FORTNS = llaves[85]
            SENDCIP = llaves[86]
            FORCIP = llaves[87]
            ANIMODE = llaves[88]
            ANICLI = llaves[89]
            EQUAL_ACCESS_ = llaves[90]
            EQUAL_ACCESS = llaves[91]
            SNDLCINF = llaves[92]
            CDR = llaves[93]
            HOCDR = llaves[94]
            CDBSUB = llaves[95]
            TRNKUSE = llaves[96]
            PREVNPFI = llaves[97]


            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # CPI INTERROGATE PARAMETER SET
                    # # ZCPI:OUT:NCCP=PAD;
                    """
                        CPI: <type of parameter set>:
                        ( (NCCP = <name of parameter set>... | ALL SETS def) |
                        (CCP = <index of parameter set>...| ALL SETS def) );
                    """
                    if str(dataframe[NCCP][index]) != "nan"  :
                        mml_command_activate = "ZCPI:OUT:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NCCP",valor=dataframe[NCCP][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CCP",valor=dataframe[CCP][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # CPJ CREATE OUTGOING PARAMETER SET:
                    # # ZCPJ:PAD:IIDCLI=Y,:::FT9IND=N,FTCIND=N::CDR=Y,HOCDR=N::;
                    """
                        CPJ:<name of parameter set>:
                        [ [IIDCLI = <set incomplete indicator with default CLI> | Y def],
                        [RICLI = <remove incomplete CLI> | N def],
                        [LONGCLI = <too long CLI handling> | N def],
                        [NOCLI = <CLI restriction> | N def],
                        [CLI = <CLI sending> | Y def],
                        [RUC = <restriction of unidentified calls> | N def <option>],
                        [NATCLI = <use national default CLI> | N def],
                        [MAXCLI = <maximum length of CLI> | 32 def],
                        [MSCCLI = <the MSS default CLI presentation> | N def],
                        [SART = <roaming status in CLI conversion> | N def],
                        [SBRN = <set subscriber called number to CLI when B roaming abroad> | N def],
                        [MCU = <MAP CLI usage> | ROC def <option>],
                        [IGNOREARR = <ignoring of ARR parameters storing> | N def <option> ],
                        [SWAPCLI = <swapping CLI to called number> | OFF def],
                        [CLISETCF = <name of CLISET in call forwarding> | DEFAULT def <option>],
                        [ABCLIF = <area based CLI formatting> | N def <option>],
                        [LENCLI = <length based CLI> | N def <option>],
                        [ACPNCLI = <additional calling party number handling> | OFF def <option>],
                        [EXACSEL = <exact calling party category selector> | N def],
                        [CLDATDEL = <delete Calling Line related data in IAM> | N def <option>] ]:
                        [ [FECHO = <forced connection of echo canceller> | N def],
                        [ISVERS = <in signalling reference to SCF> | 0 def],
                        [ITCMOD = <ITC modification> | 0 def <option>],
                        [IHOPC = <ISUP HOP counter> | 0 def <option>],
                        [SIPCF = <allow CF for trunk SIP> | N def],
                        [WBAMRRES = <wideband AMR restriction> | N def <option>],
                        [BLCSD64 = <blocking of outgoing CSD64 calls> | N def <option>],
                        [BLMM64 = <blocking of outgoing 64kbps multimedia calls> | N def <option>],
                        [OMIT5AD] = <OMIT octets 5A-5D removed from BC if protocol is not V110> | N def <option>],
                        [NAMEENQ = <enquire name database for trunk terminated calls> | N def <option>],
                        [CHANNSUP = <call hold announcement suppression> | N def <option>],
                        [NUMNORM = <number normalization in PBX/trunk terminated calls> | N def <option>],
                        [TRUNKCOD = <trunk code of the outgoing CGR> | # def <option>],
                        [CCODE = <county code of the outgoing CGR> | # def <option>],
                        [INTPRFX = <international prefix of the outgoing CGR> | # def <option>],
                        [NATPRFX = <national prefix of the outgoing CGR> | # def <option>] ]:
                        [ [OPCX = <route is to operator centrex> | N def],
                        [VPS = <route is to voice processing system> | N def],
                        [INEMO = <add EMO IN category key> | N def <option>],
                        [MMLINMCF = <multiple call forwarding> | MCFFS def <option>],
                        [SEECLIR = <CLIR indication> | Y def <option>],
                        [SPICK = <starting point of ICK> | 1 def <option>],
                        [EMER = <emergency indication> | N def <option> ],
                        [SCRECOL = <screen the connected number> | N def <option>],
                        [OCDSETCF = <name of OCD formatting set in call forwarding> | DEFAULT def <option>],
                        [RDNSETCF = <name of RDN formatting set in call forwarding> | DEFAULT def <option>],
                        [NUMORD = <number order in called number sent in IAM> | N def <option>],
                        [CDMODIND = <called party number modification set index> | 0 def <option>] ]:
                        [ [ACMF = <ACM free allowed> | N def],
                        [ANMF = <ANM free allowed> | N def],
                        [CPGF = <CPG free allowed> | N def],
                        [FIXRCI = <override routing control indicator> | F def],
                        [FT9IND = <forward T9 timer indicator> | Y def],
                        [FTCIND = <forward through-connection indicator> | Y def],
                        [SENDSP = <send subscriber profile> | N def],
                        [ECINFO = <echo canceller information> | N def ],
                        [IAMIMSI = <number of IMSI digits added to called number in IAM> | 0 def <option>],
                        [SENDMLPP = <sending of MLPP information> | N def <option>],
                        [ESRKGDP = <SCP allocated ESRK transferred in GDP> | N def <option>],
                        [JIP = <JIP transferred in IAM> | N def <option>],
                        [RIAMPAR = <restricted IAM parameter> | NONE def <option>],
                        [CWOCOT = <continue without continuity message> | N def <option>],
                        [TLN = <truncate location number> | N def <option>],
                        [PCTF = <preserve call transfer facility in CPG> | N def <option>],
                        [COTSUPP = <COT support on outgoing route> | NDEF def <option>],
                        [REVRES = <reversed reservation order> | N def <option>],
                        [PARTCH = <parallel TCH assignment> | N def <option>],
                        [IGSCPUUI = <ignore UUI from SCP> | N def <option>],
                        [RESETEC = <reset echo cancelling information> | NDEF def],
                        [NOTONCLI = <no TON in CLI> | NDEF def],
                        [SAMUNSUP = <SAM unsupported> | NDEF def],
                        [REMNAME = <remove name from outgoing IAM> | N def <option>],
                        [TRUNCNAM = <truncate name> | # def <option>],
                        [DEFNAME = <use default name> | N def <option>],
                        [NENAISUP = <NENA ISUP parameter> | N def <option>],
                        [PRGDELAY = <propagation delay on route> | 0 def <option>],
                        [SENDBNUM = <send called number as redirecting number> | N def <option>],
                        [DACCALWD = <DACC service handling> | N def <option>],
                        [SNDLCINF = <send location info in setup> | NDEF def <option>],
                        [RDNPRES = <RDN presentation> | SIG def <option>],
                        [OCNPRES = <OCN presentation> | SIG def <option>],
                        [CDPS = <MAP called party status indicator value of ACM or CPG> | NDEF def <option>]
                        [CNAPALW = <change calling name presentation to allowed> | N def <option>]]:
                        [ [SENDTNS = <sending of TNS> | NOTEX def <option>],
                        [FORTNS = <format of TNS> | NOTEX def <option>],
                        [SENDCIP = <sending of CIP> | NOTEX def <option>],
                        [FORCIP = <format of CIP> | NOTEX def <option>],
                        [ANIMODE = <ANI mode> | NOTEX def <option>],
                        [ANICLI = <ANI-CLI relation> | NOTEX def <option>] ]:
                        [ [CDR = <CDR generation> | Y def],
                        [HOCDR = <HOCDR generation> | N def],
                        [CDBSUB = <define charged subscriber> | NONE def <option>],
                        [TRNKUSE = <indicator of trunk usage> | NOTD def <option>] ];
                    """
                    if str( dataframe[NCCP][index] ) != "nan"  :
                        mml_command = "ZCPJ:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NCCP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IIDCLI",valor=dataframe[IIDCLI][index],separador=",:::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FT9IND",valor=dataframe[FT9IND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FTCIND",valor=dataframe[FTCIND][index],separador="::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDR",valor=dataframe[CDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HOCDR",valor=dataframe[HOCDR][index],separador="::;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # CPF MODIFY OUTGOING PARAMETER SET:
                    # ZCPF:NCCP=PAD:IIDCLI=Y,RICLI=N,LONGCLI=N,NOCLI=N,CLI=Y,NATCLI=N,MAXCLI=32,MSCCLI=N,SART=N,SBRN=N,MCU=ROC,IGNOREARR=N,SWAPCLI=OFF,:FECHO=N,ISVERS=0,SIPCF=N,:OPCX=N,VPS=N,INEMO=N,MMLINMCF=MCFFS,SEECLIR=Y,EMER=N,:::::;
                    """
                        CPF:(<name of parameter set> | <index of parameter set>):
                        [ [IIDCLI = <set incomplete indicator with default CLI>],
                        [RICLI = <remove incomplete CLI>],
                        [LONGCLI = <too long CLI handling>],
                        [NOCLI = <CLI restriction>] |
                        [CLI = <CLI sending>],
                        [RUC = <restriction of unidentified calls> <option>],
                        [NATCLI = <use national default CLI>],
                        [MAXCLI = <maximum length of CLI>],
                        [MSCCLI = <the MSS default CLI presentation>],
                        [SART = <roaming status in CLI conversion>],
                        [SBRN = <set subscriber B-number to CLI when B roaming abroad>],
                        [MCU = <MAP CLI usage> | ROC def <option>],
                        [IGNOREARR = <ignoring of ARR parameters storing> <option>],
                        [SWAPCLI = <swapping CLI to called number>],
                        [CLISETCF = <name of CLISET in call forwarding>],
                        [ABCLIF = <area based CLI formatting>],
                        [LENCLI = <length based CLI> <option>],
                        [ACPNCLI = <additional calling party number handling> <option>],
                        [EXACSEL = <exact calling party category selector> <option>],
                        [CLDATDEL = <delete Calling Line related data in IAM> <option>] ]:
                        [ [FECHO = <forced connection of echo canceller>],
                        [ISVERS = <in signalling reference to SCF>],
                        [ITCMOD = <ITC modification> <option>],
                        [IHOPC = <ISUP HOP counter> | 0 def <option>],
                        [SIPCF = <allow CF for trunk SIP>],
                        [WBAMRRES = <wideband AMR restriction> <option>],
                        [BLCSD64 = <blocking of outgoing CSD64 calls> <option>],
                        [BLMM64 = <blocking of outgoing 64kbps multimedia calls> <option>],
                        [OMIT5AD] = <OMIT octets 5A-5D removed from BC if protocol is not V110> <option>],
                        [NAMEENQ = <enquire name database for trunk terminated calls> <option>],
                        [CHANNSUP = <call hold announcement suppression> <option>],
                        [NUMNORM = <number normalization in PBX/trunk terminated calls> <option>],
                        [TRUNKCOD = <trunk code of the outgoing CGR> <option>],
                        [CCODE = <county code of the outgoing CGR> <option>],
                        [INTPRFX = <international prefix of the outgoing CGR> <option>],
                        [NATPRFX = <national prefix of the outgoing CGR> <option>] ]:
                        [ [OPCX = <route is to operator centrex>]
                        [VPS = <route is to voice processing system>],
                        [INEMO = <add EMO IN category key> <option>],
                        [MMLINMCF = <multiple call forwarding> <option>],
                        [SEECLIR = <CLIR indication> <option>],
                        [SPICK = <starting point of ICK> <option>],
                        [EMER = <emergency indication> <option>],
                        [SCRECOL = <screen the connected number> <option>],
                        [OCDSETCF = <name of OCD formatting set in call forwarding>],
                        [RDNSETCF = <name of RDN formatting set in call forwarding>],
                        [NUMORD = <number order in called number sent in IAM>],
                        [CDMODIND = <called party number modification set index> <option>] ]:
                        [ [ACMF = <ACM free allowed>],
                        [ANMF = <ANM free allowed>],
                        [CGPF = <CPG free allowed>],
                        [FIXRCI = <override routing control indicator>],
                        [FT9IND = <forward T9 timer indicator>],
                        [FTCIND = <forward through-connection indicator>],
                        [SENDSP = <send subscriber profile>],
                        [ECINFO = <echo canceller information>],
                        [IAMIMSI = <number of IMSI digits added to called number in IAM> <option>],
                        [SENDMLPP = <sending of MLPP information> <option>],
                        [ESRKGDP = <SCP allocated ESRK transferred in GDP> <option>],
                        [JIP = <JIP transferred in IAM> <option>],
                        [RIAMPAR = <restricted IAM parameter> <option>],
                        [CWOCOT = <continue without continuity message>],
                        [TLN = <truncate location number> <option>],
                        [PCTF = <preserve call transfer facility in CPG> <option>],
                        [COTSUPP = <COT support on outgoing route> <option>],
                        [REVRES = <reversed reservation order> <option>],
                        [PARTCH = <parallel TCH assignment> <option>],
                        [IGSCPUUI = <ignore UUI from SCP> <option>],
                        [RESETEC = <reset echo cancelling information>],
                        [NOTONCLI = <no TON in CLI>],
                        [SAMUNSUP = <SAM unsupported>],
                        [REMNAME = < remove name from outgoing IAM > <option>],
                        [TRUNCNAM = <truncate name> <option>],
                        [DEFNAME = <use default name> <option>],
                        [NENAISUP = <NENA ISUO parameter option> <option>],
                        [PRGDELAY = <propagation delay on route> <option>],
                        [SENDBNUM = <send Bnumber as redirecting number> <option>],
                        [DACCALWD = <DACC service handling> | <option>],
                        [SNDLCINF = <send location info in setup> | <option>],
                        [RDNPRES = <RDN presentation> <option>],
                        [OCNPRES = <OCN presentation> <option>],
                        [CDPS = <MAP called party status indicator value of ACM or CPG> | NDEF def <option>],
                        [CNAPALW = <change calling name presentation to allowed> | N def <option>]]:
                        [ [SENDTNS = <sending of TNS> <option>],
                        [FORTNS = <format of TNS> <option>],
                        [SENDCIP = <sending of CIP> <option>],
                        [FORCIP = <format of CIP> <option>],
                        [ANIMODE = <ANI mode> <option>],
                        [ANICLI = <ANI-CLI relation> <option>] ]:
                        [ [CDR = <CDR generation>],
                        [HOCDR = <HOCDR generation>],
                        [CDBSUB = <define charged subscriber> <option>],
                        [TRNKUSE = <indicator of trunk usage> <option>] ];
                    """
                    if str( dataframe[NCCP][index] ) != "nan"  :
                        mml_command = "ZCPF:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCCP",valor=dataframe[NCCP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IIDCLI",valor=dataframe[IIDCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RICLI",valor=dataframe[RICLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LONGCLI",valor=dataframe[LONGCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOCLI",valor=dataframe[NOCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLI",valor=dataframe[CLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NATCLI",valor=dataframe[NATCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MAXCLI",valor=dataframe[MAXCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MSCCLI",valor=dataframe[MSCCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SART",valor=dataframe[SART][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SBRN",valor=dataframe[SBRN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCU",valor=dataframe[MCU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IGNOREARR",valor=dataframe[IGNOREARR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SWAPCLI",valor=dataframe[SWAPCLI][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FECHO",valor=dataframe[FECHO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ISVERS",valor=dataframe[ISVERS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SIPCF",valor=dataframe[SIPCF][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPCX",valor=dataframe[OPCX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VPS",valor=dataframe[VPS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INEMO",valor=dataframe[INEMO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MMLINMCF",valor=dataframe[MMLINMCF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SEECLIR",valor=dataframe[SEECLIR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EMER",valor=dataframe[EMER][index],separador=",:::::;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # CPF MODIFY OUTGOING PARAMETER SET:
                    # ZCPF:NCCP=PAD::::ACMF=N,ANMF=N,CPGF=N,FIXRCI=F,FT9IND=N,FTCIND=N,ECINFO=N,SENDMLPP=N,CWOCOT=N,COTSUPP=NDEF,RESETEC=NDEF,NOTONCLI=NDEF,SAMUNSUP=NDEF,SNDLCINF=NDEF,::CDR=Y,HOCDR=N,::;
                    if str( dataframe[NCCP][index] ) != "nan"  :
                        mml_command = "ZCPF:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCCP",valor=dataframe[NCCP][index],separador="::::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACMF",valor=dataframe[ACMF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANMF",valor=dataframe[ANMF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CPGF",valor=dataframe[CPGF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FIXRCI",valor=dataframe[FIXRCI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FT9IND",valor=dataframe[FT9IND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FTCIND",valor=dataframe[FTCIND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ECINFO",valor=dataframe[ECINFO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SENDMLPP",valor=dataframe[SENDMLPP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CWOCOT",valor=dataframe[CWOCOT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="COTSUPP",valor=dataframe[COTSUPP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RESETEC",valor=dataframe[RESETEC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOTONCLI",valor=dataframe[NOTONCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAMUNSUP",valor=dataframe[SAMUNSUP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SNDLCINF",valor=dataframe[SNDLCINF][index],separador=",::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDR",valor=dataframe[CDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HOCDR",valor=dataframe[HOCDR][index],separador=",::;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, accion = accion )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, accion = "REVISAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'scp_call_control_parameters':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # CP - Call Control Parameters Handling
            #
            # CPI INTERROGATE PARAMETER SET
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985605","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_PARAMETER_SET_-NCCP-',
                        'INDEX_OF_PARAMETER_SET_-CCP-',
                        'ANALYSIS_TREE_FOR_CALLED_PARTY_NUMBER_-CDPTREE-',
                        'ANALYSIS_TREE_FOR_CALLING_PARTY_NUMBER_-CGPTREE-',
                        'ANALYSIS_TREE_FOR_ORIGINAL_CALLED_PARTY_NUMBER_-OCDTREE-',
                        'ANALYSIS_TREE_FOR_REDIRECTING_PARTY_NUMBER_-RDNTREE-',
                        'ANALYSIS_TREE_FOR_C_NUMBER_-CTREE-',
                        'MS100_GRANULARITY_IN_SINAP_ACR_-ACR100MS-',
                        'TIME_AND_DATE_EXTENSION_IN_ACR_AND_CIRP_-EXTTIME-',
                        'IMEI_IS_SENT_IN_BLOCATION_FIELD_OF_IDP_ON_SIEMENS_INAP_-IMEIBLOC-',
                        'DELAYED_IN_SESSION_ENDING_TIMEOUT_-INENDDELAY-',
                        'VERSION_OF_CAMEL_APPLICATION_PART_-CAP-',
                        'CALLED_PARTY_NUMBER_AS_SMSC_OR_B_NUMBER_-CDPBCD-',
                        'TYPE_OF_THE_CAMEL_SUBSCRIPTION_INFORMATION_-CSITYPE-',
                        'CALLING_PARTY_CATEGORY_SHOULD_BE_SENT_-CGPCAT-',
                        'LOCATION_NUMBER_SHOULD_BE_SENT_-LOCNUM-',
                        'HEXADECIMAL_DIGIT_PREFIX_FOR_SMSC_ADDRESS_-HEXDIG-',
                        'SUPPORT_OF_ETC_OPERATION_IN_CASE_OF_FAX-DATA_CALLS_-ETCDCALL-',
                        'TIMESLOT_FOR_IN_ALERTING_TONE_-INATTS-',
                        'HANDLING_OF_THE_CALLED_PARTY_NUMBER_-CDPHAN-',
                        'CONFIGURABLE_CS_REMOVAL_-AUTORELEN-',
                        'DURATION_OF_THE_NO_ANSWER_TIMER_-NOANSTIM-',
                        'MODIFY_THE_NO_ANSWER_TIMER_SENT_BY_SCP_-NOANSPRI-',
                        'TDP2__SENT_IN_THE_IDP_-TDP3TOTDP2-',
                        'DISABLE_CALL_GAPPING_ON_SERVICE_BASED_-DISGAPPING-',
                        'ADDITIONAL_CGPA_HANDLING_-ADDCGPA-',
                        'USER_INTERACTION_CHARGEABILITY_-UICHRG-',
                        'ZONING_METHOD_-ZONINGMETHOD-',
                        'DEFAULT_CHARGING_ZONE_FOR_IN_SERVICES_-DEFCHAZONE-',
                        'SOA_DEPENDENT_HANDLING_OF_ACM-CPG_-SOAACM-',
                        'EXACT_CALLING_PARTY_CATEGORY_SELECTOR_-EXACSEL-',
                        'ECF_HANDLING_FOR_PREPAID_SUBSCRIBERS_-ECFPREPAID-',
                        'ISDN_BC_IS_SENT_TO_INAP_IDP_-ISDNBCIDP-',
                        'IN_TRIGGERING_PARALLEL_WITH_ASSIGNMENT_PROCEDURE_-INPASS-',
                        'SENDING_OF_THE_ANM-CON_OPERATIONS_WHEN_ETC-CTR_OPERATION_IS_RECEIVED_-BWTC-',
                        'NUMBER_TO_USE_IN_THE_LOCATIONNUMBER_FIELD_IN_IDP_FOR_ORIGINATING_TRIGGERS_-LOCNBR-',
                        'CHANGE_CUE_TO_CON_IN_GW-DP12_-CUETOCON-',
                        'REMOVE_EXTENSION_PARAMETERS_FROM_IDP_-RIEP-',
                        'DEFAULT_BEARER_CAPABILITY_BASED_ON_THE_TRANSMISSION_MEDIUM_REQUIREMENT_-IDPDEFBC-',
                        'DIALLED_DIGITS_BE_SENT_INSTEAD_OF_THE_CALLED_PARTY_NUMBER_IN_INITIAL_DP_-_DDTOIDP-',
                        'DISCONNECT_LEG_HANDLE_IN_MIDCALL_DP_-DLINDP8-',
                        'CON.DRA_AND_IDP.CDPA_BE_NORMALIZED_BEFORE_THE_NUMBER_COMPARISON_OR_NOT_-ENHCOMP-',
                        'T-CSIS_WILL_BE_SUPRESSED_WHEN_ABORT_IS_RECEIVED_-TCSISUPA-',
                        'ABORT_RECEIVED_FROM_SCP_WILL_BE_HANDLED_AS_CONNECT_TO_CALLED_NUMBER_-ABRTOCON-',
                        'REDIR_INFORMATION_SUPRESSED_BEFORE_OUTGOING_CALL_CONTROL_OR_NOT__-SUPRDBOC-',
                        'CALL_PERIOD_ROUNDED_UP_IN_ACRS_OR_NOT_-CPROUNDUP-',
                        'ANALYSIS_TREE_FOR_RECEIVED_DIGITS_ZONING_-CHATREE-',
                        'FORCED_ROUTING_INSTRUCTION_-FCDROUT-',
                        'INSU_CDR_EXTENSION_FOR_CAMEL_-INSUEXT-',
                        'SUPPORT_OF_FOLLOW_ON_CALL_DURING_ACTIVE_PHASE_OF_THE_CALL_-DLLEG2-',
                        'AC-ACR_AND_ERB_INTERWORKING_WITH_FREE_CALLS_-ACRFREE-',
                        'USE_DEFAULT_CLI_IN_IDP_-DEFCLI-',
                        'AUTOMATIC_HALF_CALL_ON_MGCS_-HALFCALLMGCS-',
                        'RELEASE_CALL_NO_CLI_-RCNCLI-', 'IN_SERVICE_CDR_GENERATION_-SRVCDRGEN-',
                        'ROUNDING_UP_OF_CALLCONNECTEDELAPSEDTIME_OF_CIRP_-CIRROUNDUP-',
                        'REMOVE_REDIRECTING_INFO_FROM_IDP_-RRDRINFO-',
                        'SUPPRESS_FORWARD_CDR_GENERATION_-SUPFCDRG-',
                        'CHARGING_ZONE_PRIORITY_-CHRGZONEPRIO-',
                        'DO_NOT_GENERATE_ACM_AFTER_CONNECT_IS_RECEIVED_-NOACMCON-',
                        'LTE_LOCATION_TYPE_-LOCTYPE-',
                        'LTE_LOCATION_SENDING_-LTE_LOCATION_SENDING-', 'CDPPRT',
                        'CALLED_PARTY_NUMBER_OR_PORTED_DIALLED_NUMBER_TO_IDP_-PRTOVR-',
                        'USE_GROUP_NUMBER_IN_IDP.CDP-GRPNUMINIDP-', 'PRTOVR', 'IDCONCOMP',
                        'IMEICAMEL2', 'KEEP_CAUSE_CODE_OF_REPORTED_DP',
                        'Np_Ica_Leg_Trear_-TRNPICA-', 'Discard_CMN_Node_-DISCMN-',
                        'STATUS_OF_MOBILE_NUMBER_PORTABILITY_IN_TRIGGER_-MNPTRIG-',
                        'IMEICAMEL3', 'ORIGFWTOIRI', 'IDISARMDISCDP',
                        'PRESERVE_EMERGENCY_FLAG_-PRESEMEFL-']

            NCCP = llaves[2]
            CCP = llaves[3]
            CDPTREE = llaves[4]
            CGPTREE = llaves[5]
            OCDTREE = llaves[6]
            RDNTREE = llaves[7]
            CTREE = llaves[8]
            ACR100MS = llaves[9]
            EXTTIME = llaves[10]
            IMEIBLOC = llaves[11]
            INENDDELAY = llaves[12]
            CAP = llaves[13]
            CDPBCD = llaves[14]
            CSITYPE = llaves[15]
            CGPCAT = llaves[16]
            LOCNUM = llaves[17]
            HEXDIG = llaves[18]
            ETCDCALL = llaves[19]
            INATTS = llaves[20]
            CDPHAN = llaves[21]
            AUTORELEN = llaves[22]
            NOANSTIM = llaves[23]
            NOANSPRI = llaves[24]
            TDP3TOTDP2 = llaves[25]
            DISGAPPING = llaves[26]
            ADDCGPA = llaves[27]
            UICHRG = llaves[28]
            ZONINGMETHOD = llaves[29]
            DEFCHAZONE = llaves[30]
            SOAACM = llaves[31]
            EXACSEL = llaves[32]
            ECFPREPAID = llaves[33]
            ISDNBCIDP = llaves[34]
            INPASS = llaves[35]
            BWTC = llaves[36]
            LOCNBR = llaves[37]
            CUETOCON = llaves[38]
            RIEP = llaves[39]
            IDPDEFBC = llaves[40]
            _DDTOIDP = llaves[41]
            DLINDP8 = llaves[42]
            ENHCOMP = llaves[43]
            TCSISUPA = llaves[44]
            ABRTOCON = llaves[45]
            SUPRDBOC = llaves[46]
            CPROUNDUP = llaves[47]
            CHATREE = llaves[48]
            FCDROUT = llaves[49]
            INSUEXT = llaves[50]
            DLLEG2 = llaves[51]
            ACRFREE = llaves[52]
            DEFCLI = llaves[53]
            HALFCALLMGCS = llaves[54]
            RCNCLI = llaves[55]
            SRVCDRGEN = llaves[56]
            CIRROUNDUP = llaves[57]
            RRDRINFO = llaves[58]
            SUPFCDRG = llaves[59]
            CHRGZONEPRIO = llaves[60]
            NOACMCON = llaves[61]
            LOCTYPE = llaves[62]
            LTE_LOCATION_SENDING = llaves[63]
            CDPPRT= llaves[64]
            PRTOVR = llaves[65]
            GRPNUMINIDP = llaves[66]
            PRTOVR= llaves[67]
            IDCONCOMP= llaves[68]
            IMEICAMEL2= llaves[69]
            KEEP_CAUSE_CODE_OF_REPORTED_DP= llaves[70]
            TRNPICA = llaves[71]
            DISCMN = llaves[72]
            MNPTRIG = llaves[73]
            IMEICAMEL3= llaves[74]
            ORIGFWTOIRI= llaves[75]
            IDISARMDISCDP= llaves[76]
            PRESEMEFL = llaves[77]

            cont = 0

            if accion == "CREATE":
                mml = []
                mml_activate = ['ZCPI:SCP:NCCP=DEFAULT;']

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, accion= "REVISAR" )

            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
