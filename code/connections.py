from core import *


class Connections(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['circuit_groups']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))


        if hoja == "circuit_groups":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                       RC - Circuit Group Handling
            # RCC CREATE CIRCUIT GROUP:   ZRCC:TYPE=BICC,NCGR=IPV23ARA,CGR=2602:DIR=BI,NET=NA0,SPC=07DE,LSI=BICC0:METHOD=2,INR=IBIC0,TREE=90,NCCP=INTERMSS:;
            # RCM MODIFY ADDITIONAL CIRCUIT GROUP PARAMETERS  :    ZRCM:CGR=2602:UPDR=2602:;
            # RCA ADD CIRCUITS TO CIRCUIT GROUP               :    ZRCA:CGR=2602:CIC=0&&30:UNIT=GISU:;
            #  RCC, RCA, RCM, RCN, RCD, RCR
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986752","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CIRCUIT_GROUP_NAME_-NCGR-', 'CIRCUIT_GROUP_NUMBER_-CGR-', 'CIRCUIT_GROUP_TYPE_-TYPE-',
                      'DIRECTION_-DIR-', 'SIGNALLING_NETWORK_-NET-', 'SIGNALING_POINT_CODE_-SPC-', 'AUTOMATIC_CONGESTION_CONTROL_TYPE_-ACCTYPE-',
                      'LINE_SIGNALLING_-LSI-', 'AUXILIARY_SIGNALLING_-ASI-', 'INTERFACE_-IFAC-', 'CIRCUIT_GROUP_HUNTED_-HUNTED-',
                      'FULLY_QUALIFIED_DOMAIN_NAME_-FQDN-', 'USER_PART_-UPART-', 'USE_OF_SPECIAL_CGR_-USE-', 'CALL_CONTROL_PARAMETER_SET_-NCCP-',
                      'DUAL_SEIZURE_PREVENTION_METHOD_-METHOD-', 'INCOMING_REGISTER_SIGNALING_-INR-', 'ANALYSIS_TREE_-TREE-', 'NAME_OF_MGW_-MGW-',
                      'NAME_OF_DESTINATION_MGW_-DMGW-', 'NUMBER_OF_PCM_AT_THE_DESTINATION_MGW_-DPCM-', 'CIRCUITS_-CRCT-', 'TERMINATION_ID_-TERMID-',
                      'HUNTING_GROUP_-HGR-', 'HUNTING_METHOD_IN_1ST_HUNTING_GROUP_-HM1-', 'HUNTING_METHOD_IN_2ND_HUNTING_GROUP_-HM2-', 'HUNTING_ORDINAL_NUMBER_-ORD-',
                      'CONTROL_OF_CIRCUIT_-CTRL-', 'CIRCUITS_IN_REVERSE_ORDER_-REV-', 'STEP_OF_ADDED_CIRCUITS_-ORDSTEP-', 'STEP_OF_CIRCUITS_-CRCTSTEP-',
                      'NAME_OF_D-CHANNEL_SYSTEM_-DCS-', 'CALL_INSTANCE_CODE_-CIC-', 'NUMBER_OF_PCM-SYSTEM_-CCSPCM-', 'CIRCUIT_IDENTIFICATION_CODE_-CIC-',
                      'DIRECTION_OF_CIC_-CICDIR-', 'STEP_OF_CIC_-CICSTEP-', 'CONTROL_UNIT_-UNIT-', 'CONTROL_UNIT_INDEX_-INDEX-', 'TERMINATION_PCM_-TERMPCM-',
                      'SIP_TRANSPORT_-SIPTRA-', 'NEW_NAME_OF_CIRCUIT_GROUP_-NEWNAME-', 'NUMBER_OF_SIP_VIRTUAL_CIRCUITS_TO_BE_RESERVED_-AMOUNT-',
                      'RCN_PARAMETERS_-_REJECTION_PERCENTAGE_FOR_C11_AND_DR_TRAFFIC_-REJ11-',
                      'RCN_PARAMETERS_-_CONTROL_ACTION_FOR_C11_AND_DR_TRAFFIC_-ACT11-',
                        'RCN_PARAMETERS_-_REJECTION_PERCENTAGE_FOR_C11_AND_ART_TRAFFIC_-REJ12-',
                        'RCN_PARAMETERS_-_CONTROL_ACTION_FOR_C11_AND_ART_TRAFFIC_-ACT12-',
                        'RCN_PARAMETERS_-_REJECTION_PERCENTAGE_FOR_C12_AND_DR_TRAFFIC_-REJ21-',
                        'RCN_PARAMETERS_-_CONTROL_ACTION_FOR_C12_AND_DR_TRAFFIC_-ACT21-',
                        'RCN_PARAMETERS_-_REJECTION_PERCENTAGE_FOR_C12_AND_ART_TRAFFIC_-REJ22-',
                        'RCN_PARAMETERS_-_CONTROL_ACTION_FOR_C12_AND_ART_TRAFFIC_-ACT22-',
                        'ADAPTIVE_AUTOMATIC_CONGESTION_CONTROL_-ACLSET-',
                        'RCN_PARAMETERS_-_FIRST_RESERVATION_THRESHOLD_-TRES1-',
                        'RCN_PARAMETERS_-_SECOND_RESERVATION_THRESHOLD_-TRES2-',
                        'RCN_PARAMETERS_-_DR1A_TRAFFIC_TRES1_REACHED_-DR1A-',
                        'RCN_PARAMETERS_-_ART1A_TRAFFIC_TRES1_REACHED_-ART1A-',
                        'RCN_PARAMETERS_-_DR2A_TRAFFIC_TRES2_REACHED_-DR2A-',
                        'RCN_PARAMETERS_-_ART2A_TRAFFIC_TRES2_REACHED_-ART2A-',
                        'RCN_PARAMETERS_-_CONTROL_ACTION_A_-ACTA-',
                        'RCN_PARAMETERS_-_DR1B_TRAFFIC_TRES1_REACHED_-DR1B-',
                        'RCN_PARAMETERS_-_ART1B_TRAFFIC_TRES1_REACHED_-ART1B-',
                        'RCN_PARAMETERS_-_DR2B_TRAFFIC_TRES2_REACHED_-DR2B-',
                        'RCN_PARAMETERS_-_ART2B_TRAFFIC_TRES2_REACHED_-ART2B-',
                        'RCN_PARAMETERS_-_COTROL_ACTION_B_-ACTB-',
                        'RCN_PARAMETERS_-_DR1C_TRAFFIC_TRES1_REACHED_-DR1C-',
                        'RCN_PARAMETERS_-_ART1C_TRAFFIC_TRES1_REACHED_-ART1C-',
                        'RCN_PARAMETERS_-_DR2C_TRAFFIC_TRES2_REACHED_-DR2C-',
                        'RCN_PARAMETERS_-_ART2C_TRAFFIC_TRES2_REACHED_-ART2C-',
                        'INTIAL_RESTRICTION_PERCENTAGE_-INIT-',
                        'MINIMUM_RESTRICTION_PERCENTAGE_-MIN-',
                        'MAXIMUM_RESTRICTION_PERCENTAGE_-MAX-',
                        'TERMINATION_TIME_OF_TRAFFIC_RESTRICTION_-T1-',
                        'TARGET_REJECTION_RATE_-TARGET-',
                        'ACTIVATION_RATE_-ARATE-',
                        'ACTION_FOR_DIRECT_ROUTED_TRAFFIC_-ACT1-',
                        'ACTION_FOR_ALTERNATIVE_ROUTED_TRAFFIC_-ACT2-',
                        'RCN_PARAMETERS_-_COTROL_ACTION_C_-ACTC-',
                        'RCM_PARAMETERS_-_STORED_DIGITS_-STD-',
                        'RCM_PARAMETERS_-_EXTERNAL_SUBSCRIBER_CATEGORY_-EC-',
                        'RCM_PARAMETERS_-_AREA_CODE_-AREA-',
                        'RCM_PARAMETERS_-_DIGITS_BEFORE_ANALYSIS_-DBA-',
                        'RCM_PARAMETERS_-_PRIORITY_OF_CIRCUIT_GROUP_-PRI-',
                        'RCM_PARAMETERS_-_CHARGING_ORIGIN_-CORG-',
                        'RCM_PARAMETERS_-_DETAILED_CHARGING_-DCA-',
                        'RCM_PARAMETERS_-_ARF_CIRCUIT_GROUP_-ARF-',
                        'RCM_PARAMETERS_-_CENTREX_CIRCUIT_GROUP_-CX-',
                        'RCM_PARAMETERS_-_CHARGING_IS_TRANSFERRED_-CTR-',
                        'RCM_PARAMETERS_-_MISSING_A_NUMBERS_-MAN-',
                        'RCM_PARAMETERS_-_ADMISTRATIONAL_A-SUBSCRIBER_NUMBER_-AAN-',
                        'RCM_PARAMETERS_-_NUMBER_COMPLETE_-NUCO-',
                        'RCM_PARAMETERS_-_TEST_ANALYSIS_IN_CIRCUIT_GROUP_-TA-',
                        'RCM_PARAMETERS_-_AUTOMATIC_TRANSMISSION_MEASURING_EQUIPMENT_-ATME-',
                        'RCM_PARAMETERS_-_DIGITAL_CIRCUIT_MULTIPLICATION_EQUIPMENT_-DCME-',
                        'RCM_PARAMETERS_-_ECHO_CANCELLER_-ECHO-',
                        'RCM_PARAMETERS_-_RSU_CIRCUIT_GROUP_-RSU-',
                        'RCM_PARAMETERS_-_CALLING_LINE_IDENTIFICATION_RESTRICTION_-CLIR-',
                        'RCM_PARAMETERS_-_DIRECT_CHARGING_CLASS_-DCC-',
                        'RCM_PARAMETERS_-_SERVICE_SET_-SSET-',
                        'RCM_PARAMETERS_-_LOCATION_-LOC-',
                        'RCM_PARAMETERS_-_LOCATION_INFORMATION_-LC-',
                        'RCM_PARAMETERS_-_IS_CHARGING_MESSAGE_POSSIBLE_IN_CIRCUIT_GROUP_-CHRG-',
                        'RCM_PARAMETERS_-_IS_CHARGING_INFO_ONLY_FOR_AOC_-OAOC-',
                        'RCM_PARAMETERS_-_DEFAULT_NO_AS_NN_FLAG_-DNN-',
                        'RCM_PARAMETERS_-_RECEIVED_CLI_DISPLAY_QUALIFIER_-RDQ-',
                        'RCM_PARAMETERS_-_DEFAULT_CLI_DISPLAY_QUALIFIER_-DDQ-',
                        'RCM_PARAMETERS_-_DEFAULT_CLI_-CLI-',
                        'RCM_PARAMETERS_-_INCOMING_CIRCUIT_GROUP_ORIGIN_-IGOR-',
                        'RCM_PARAMETERS_-_CHARGE_BAND_SUPPORTED_-SCBM-',
                        'RCM_PARAMETERS_-_CHARGE_INFORMATION_DURING_ESTABLISHMENT_SUPPORTED_-SCIE-',
                        'RCM_PARAMETERS_-_CHARGE_INFORMATION_DURING_CONVERSION_SUPPORTED_-SCIC-',
                        'RCM_PARAMETERS_-_CHOICE_OF_ANALYSIS_TREE_-ECAT-',
                        'RCM_PARAMETERS_-_CARRIER_ACCESS_CODE_-CAC-',
                        'RCM_PARAMETERS_-_INTERNATIONAL_DEFAULT_CLI_-ICLI-',
                        'RCM_PARAMETERS_-_CARRIER_ACCESS_DEACTIVATION_-CA-',
                        'RCM_PARAMETERS_-_INTERNATIONAL_CARRIER_ACCESS_CODE_-CACI-',
                        'RCM_PARAMETERS_-_INTERNATIONAL_CARRIER_ACCESS_DEACTIVATION_-CAI-',
                        'RCM_PARAMETERS_-_REMNANT_TRAFFIC_DISTRIBUTION_-REMN-',
                        'RCM_PARAMETERS_-_ASYMMETRIC_THROUGH_CONNECTION_-ASTC-',
                        'RCM_PARAMETERS_-_ADDRESS_PRESENTATION_RESTRICTED_INFORMATION_-APRI-',
                        'RCM_PARAMETERS_-_RESTRICTS_SENDING_OF_ADDITIONAL_CONNECTED_NUMBER_-ACOR-',
                        'RCM_PARAMETERS_-_RESTRICTS_SENDING_OF_REDIRECTION_NUMBER_-RDR-',
                        'RCM_PARAMETERS_-_REDIRECTING_NUMBER_PRESENTATION_RESTRICTION_-RNPR-',
                        'RCM_PARAMETERS_-_RESTRICTED_FACILITIES_-RFCL-',
                        'RCM_PARAMETERS_-_PREFERRED_INTEREXCHANGE_CARRIER_LOCK_-PLOCK-',
                        'RCM_PARAMETERS_-_CHARGE_NUMBER_FOR_CIRCUIT_GROUP_-CHRN-',
                        'RCM_PARAMETERS_-_HOT_BILLING_-HB-',
                        'RCM_PARAMETERS_-_NUMBER_OF_COPIED_CIRCUIT_GROUP_-CCGR-',
                        'RCM_PARAMETERS_-_DIGITAL_ATTENUATION_VALUE_-ATV-',
                        'RCM_PARAMETERS_-_END_OF_SELECTION_ANALYSIS_RESULT_GROUP_INDEX_-EOS-',
                        'RCM_PARAMETERS_-_USER_PLANE_DESTINATION_REFERENCE_-UPDR-',
                        'RCM_PARAMETERS_-_QUASI_ASSOCIATION_-QACGR-',
                        'RCM_PARAMETERS-_ETFO_CAPABILITY_FEATURE_-ETFO-',
                        'ISUP_ADDITIONAL_OPC_INDEX_-_IAOI_-',
                        'OPC',
                        'SRS' ]

            NCGR = llaves[2]
            CGR = llaves[3]
            TYPE = llaves[4]
            DIR = llaves[5]
            NET = llaves[6]
            SPC = llaves[7]
            ACCTYPE = llaves[8]
            LSI = llaves[9]
            ASI = llaves[10]
            IFAC = llaves[11]
            HUNTED = llaves[12]
            FQDN = llaves[13]
            UPART = llaves[14]
            USE = llaves[15]
            NCCP = llaves[16]
            METHOD = llaves[17]
            INR = llaves[18]
            TREE = llaves[19]
            MGW = llaves[20]
            DMGW = llaves[21]
            DPCM = llaves[22]
            CRCT = llaves[23]
            TERMID = llaves[24]
            HGR = llaves[25]
            HM1 = llaves[26]
            HM2 = llaves[27]
            ORD = llaves[28]
            CTRL = llaves[29]
            REV = llaves[30]
            ORDSTEP = llaves[31]
            CRCTSTEP = llaves[32]
            DCS = llaves[33]
            CIC = llaves[34]
            CCSPCM = llaves[35]
            CIC = llaves[36]
            CICDIR = llaves[37]
            CICSTEP = llaves[38]
            UNIT = llaves[39]
            INDEX = llaves[40]
            TERMPCM = llaves[41]
            SIPTRA = llaves[42]
            NEWNAME = llaves[43]
            AMOUNT = llaves[44]
            REJ11 = llaves[45]
            ACT11 = llaves[46]
            REJ12 = llaves[47]
            ACT12 = llaves[48]
            REJ21 = llaves[49]
            ACT21 = llaves[50]
            REJ22 = llaves[51]
            ACT22 = llaves[52]
            ACLSET = llaves[53]
            TRES1 = llaves[54]
            TRES2 = llaves[55]
            DR1A = llaves[56]
            ART1A = llaves[57]
            DR2A = llaves[58]
            ART2A = llaves[59]
            ACTA = llaves[60]
            DR1B = llaves[61]
            ART1B = llaves[62]
            DR2B = llaves[63]
            ART2B = llaves[64]
            ACTB = llaves[65]
            DR1C = llaves[66]
            ART1C = llaves[67]
            DR2C = llaves[68]
            ART2C = llaves[69]
            INIT = llaves[70]
            MIN = llaves[71]
            MAX = llaves[72]
            T1 = llaves[73]
            TARGET = llaves[74]
            ARATE = llaves[75]
            ACT1 = llaves[76]
            ACT2 = llaves[77]
            ACTC = llaves[78]
            STD = llaves[79]
            EC = llaves[80]
            AREA = llaves[81]
            DBA = llaves[82]
            PRI = llaves[83]
            CORG = llaves[84]
            DCA = llaves[85]
            ARF = llaves[86]
            CX = llaves[87]
            CTR = llaves[88]
            MAN = llaves[89]
            AAN = llaves[90]
            NUCO = llaves[91]
            TA = llaves[92]
            ATME = llaves[93]
            DCME = llaves[94]
            ECHO = llaves[95]
            RSU = llaves[96]
            CLIR = llaves[97]
            DCC = llaves[98]
            SSET = llaves[99]
            LOC = llaves[100]
            LC = llaves[101]
            CHRG = llaves[102]
            OAOC = llaves[103]
            DNN = llaves[104]
            RDQ = llaves[105]
            DDQ = llaves[106]
            CLI = llaves[107]
            IGOR = llaves[108]
            SCBM = llaves[109]
            SCIE = llaves[110]
            SCIC = llaves[111]
            ECAT = llaves[112]
            CAC = llaves[113]
            ICLI = llaves[114]
            CA = llaves[115]
            CACI = llaves[116]
            CAI = llaves[117]
            REMN = llaves[118]
            ASTC = llaves[119]
            APRI = llaves[120]
            ACOR = llaves[121]
            RDR = llaves[122]
            RNPR = llaves[123]
            RFCL = llaves[124]
            PLOCK = llaves[125]
            CHRN = llaves[126]
            HB = llaves[127]
            CCGR = llaves[128]
            ATV = llaves[129]
            EOS = llaves[130]
            UPDR = llaves[131]
            QACGR = llaves[132]
            ETFO = llaves[133]
            IAOI = llaves[134]
            OPC= llaves[135]
            SRS= llaves[136]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                tipo=""

                cont=0
                for index, row in dataframe.iterrows():
                    #mml_command = "ZRCC:"

                    # RCC CREATE CIRCUIT GROUP - TIPE BI y BICC
                    # ZRCC:TYPE=BICC, NCGR=IPV23ARA, CGR=2602: DIR=BI, NET=NA0, SPC=07DE, LSI=BICC0: METHOD=2, INR=IBIC0, TREE=90, NCCP=INTERMSS:;
                    """
                        LSI = <line signalling> ] :
                        IF DIR IN/BI
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ];
                        TYPE CCS (block 2 and 3)
                        [ DIR = <direction> |
                        NET = <signalling network> |
                        SPC = <signalling point code> |
                        LSI = <line signalling> |
                        IFAC = <interface> <optional> ] :
                        IF DIR IN
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ] ;
                        IF DIR BI
                        [ METHOD = <method> |
                        INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ] ;
                        TYPE ECCS (block 2 and 3) (MSC Server)
                        [ DIR = <direction> |
                        NET = <signalling network> |
                        SPC = <signalling point code> |
                        LSI = <line signalling> |
                        IFAC = <interface> <optional> |
                        UPART = <user part> ] :
                        IF DIR IN
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> |
                        MGW = <name of the media gateway> ] ;
                        IF DIR BI
                        [ METHOD = <method> |
                        INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> |
                        MGW = <name of the media gateway> ] ;
                        TYPE DCS (block 2 and 3)
                        [ LSI = <line signalling> ] :
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ] ;
                        SPE (block 2 and 3)
                        [ HUNTED = <cgr hunted>
                        USE = <use of spe cgr> ] ;
                        [ INR = <incoming register signalling><optional> |
                        TREE = <analysis tree><optional> ] ;
                        IF USE = INTC, OLCM or EOLCM (MSC Server)
                        [ MGW = <name of the media gateway> ] ;
                        IPT (block 2 and 3)
                        [ LSI = <line signalling> |
                        FQDN = <fully qualified domain name> ] :
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ] ;
                        IPT or SIP (block 2 and 3) (IPT Gateway)
                        [ LSI = <line signalling> |
                        FQDN = <fully qualified domain name> |
                        ASI = <auxiliary signalling> ] :
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> ] ;
                        TYPE TDMC (block 2 and 3) (MSC Server)
                        [ (block 2 is empty) ] :
                        [ MGW = <name of the media gateway> |
                        DMGW = <name of the destination media gateway> ] ;
                        TYPE EDCS (block 2 and 3) (MSC Server)
                        [ LSI = <line signalling> |
                        UPART = <user part> ] :
                        [ INR = <incoming register signalling> |
                        TREE = <analysis tree> |
                        NCCP = <name of call control parameter set> |
                        MGW = <name of the media gateway> ] ;
                    """
                    if dataframe[TYPE][index] == "BICC":
                        tipo = str(dataframe[TYPE][index])
                        mml_command = "ZRCC:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCGR",valor=dataframe[NCGR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGR",valor=dataframe[CGR][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIR",valor=dataframe[DIR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NET",valor=dataframe[NET][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPC",valor=dataframe[SPC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LSI",valor=dataframe[LSI][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IFAC",valor=dataframe[IFAC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPART",valor=dataframe[UPART][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="METHOD",valor=dataframe[METHOD][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INR",valor=dataframe[INR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCCP",valor=dataframe[NCCP][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                        # ZRCI:SEA=3:CGR=2602:PRINT=2;
                        mml_command_activate = "ZRCI:SEA=3:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="CGR", valor=dataframe[CGR][index],separador=":PRINT=2;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1



                    # RCN MODIFY CIRCUIT GROUP
                    # ZRCN:T
                    """
                        RCN: [ NCGR = <circuit group name(s)> |
                        CGR = <circuit group number(s)> |
                        :AUTOMATIC CONGESTION CONTROL (ACC/AACC): (block 2)
                        [ TREE = <analysis tree> |
                        INR = <incoming register signalling> |
                        LSI = line signalling> |
                        NCCP = <call control parameter set> |
                        HM1 = <hunting method in first hgr> |
                        HM2 = <hunting method in second hgr> |
                        DIR = <direction> |
                        NEWNAME = <new circuit group name> |
                        FQDN = <fully qualified domain name> |
                        ASI = <auxiliary signalling> ] |
                        MGW = <name of the media gateway> ] :
                        ACC/AACC <optional> (block 2)
                        [ NET = <network index> |
                        SPC = <signalling point> |
                        ACCTYPE = <automatic congestion control type> |
                        ACC <optional> (block 3)
                        [ REJ11 = <rejection percentage for cl1 and dr traffic> |
                        ACT11 = <control action for cl1 and dr traffic> |
                        REJ12 = <rejection percentage for cl1 and art traffic> |
                        ACT12 = <control action for cl1 and art traffic> |
                        REJ21 = <rejection percentage for cl2 and dr traffic> |
                        ACT21 = <control action for cl2 and dr traffic> |
                        REJ22 = <rejection percentage for cl2 and art traffic> |
                        ACT22 = <control action for cl2 and art traffic> ] ;
                        AACC <optional> (block 3)
                        [ ALCSET = <acl setting method> |
                        INIT = <initial restriction percentage> |
                        MIN = <minimum restriction percentage> |
                        MAX = <maximum restriction percentage> |
                        T1 = <terminatin time of traffic restriction> |
                        TARGET = <target rejection rate> |
                        ARATE = <activation rate> |
                        ACT1 = <action for direct routed traffic> |
                        ACT2 = <action for alternative routed traffic> |
                        SCR <optional> (block 3)
                        [ TRES1 = <first reservation threshold> |
                        TRES2 = <second reservation threshold> |
                        DR1A = <dr traffic, tres1 reached> |
                        ART1A = <art traffic, tres1 reached> |
                        DR2A = <dr traffic, tres2 reached> |
                        ART2A = <art traffic, tres2 reached> |
                        ACTA = <control action> |
                        DR1B = <dr traffic, tres1 reached> |
                        ART1B = <art traffic, tres1 reached> |
                        DR2B = <dr traffic, tres2 reached> |
                        ART2B = <art traffic, tres2 reached> |
                        ACTB = <control action> |
                        DR1C = <dr traffic, tres1 reached> |
                        ART1C = <art traffic, tres1 reached> |
                        DR2C = <dr traffic, tres2 reached> |
                        ART2C = <art traffic, tres2 reached> |
                        ACTC = <control action> ] :
                        SCR (block 3)
                        [ TRES1 = <first reservation threshold> |
                        TRES2 = <second reservation threshold> |
                        DR1 = <dr traffic, tres1 reached> |
                        ART1 = <art traffic, tres1 reached> |
                        DR2 = <dr traffic, tres2 reached> |
                        ART2 = <art traffic, tres2 reached> |
                        ACT = <control action> ] ;
                    """
                    if dataframe[TYPE][index] == "BICC":
                        mml_command = "ZRCN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCGR",valor=dataframe[NCGR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGR",valor=dataframe[CGR][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HM1",valor=dataframe[HM1][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HM2",valor=dataframe[HM2][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NEWNAME",valor=dataframe[NEWNAME][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FQDN",valor=dataframe[FQDN][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASI",valor=dataframe[ASI][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MGW",valor=dataframe[MGW][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACCTYPE",valor=dataframe[ACCTYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REJ11",valor=dataframe[REJ11][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACT11",valor=dataframe[ACT11][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REJ12",valor=dataframe[REJ12][index],separador=";",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACT12",valor=dataframe[ACT12][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REJ21",valor=dataframe[REJ21][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACT21",valor=dataframe[ACT21][index],separador=";",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REJ22",valor=dataframe[REJ22][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACT22",valor=dataframe[ACT22][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # RCM MODIFY ADDITIONAL CIRCUIT GROUP PARAMETERS
                    # ZRCM:CGR=2602:UPDR=2602:;
                    """
                        RCM : ( NCGR = <circuit group name(s)>|
                        CGR = <circuit group number(s)> ) :
                        [ STD = <stored data> |
                        EC = <external subscriber category> |
                        AREA = <area code> |
                        DBA = <digits before analysis> |
                        PRI = <priority of circuit group> |
                        CORG = <charging origin> |
                        DCA = <detailed charging> |
                        ARF = <ARF circuit group> |
                        CX = <centrex circuit group> |
                        CTR = <charging is transferred> |
                        MAN = <missing A-numbers> |
                        AAN = <administrational A-subscriber number> |
                        NUCO = <number complete> |
                        TA = <test analysis in circuit group> |
                        ATME = <automatic transmission measuring equipment> |
                        DCME = <digital circuit multiplication equipment> |
                        ECHO = <echo canceller> |
                        RSU = <RSU circuit group> |
                        CLIR = <calling line identification restriction> <option> |
                        DCC = <direct charging class> <option> |
                        SSET = <service set handling> <option> |
                        LOC = <location> |
                        LC = <location information> |
                        CHRG = <is CHRG message possible in circuit group> <option> |
                        OAOC = <is charging info only for AOC> <option> |
                        DNN = <default no as nn flag> <option> |
                        RDQ = <received CLI display qualifier> <option> |
                        DDQ = <default CLI display qualifier> <option> |
                        CLI = <default CLI> <option> |
                        IGOR = <incoming circuit group origin> <option> |
                        SCBM = <charge band supported> <option> |
                        SCIE = <charge information during establishment supported> <option>
                        |
                        SCIC = <charge information during conversation supported> <option>
                        |
                        ECAT = <choice of analysis tree> <option> |
                        CAC = <carrier access code> <option> |
                        CA = <carrier access deactivation> <option> |
                        CACI = <international carrier access code> <option> |
                        CAI = <international carrier access deactivation> <option> |
                        REMN = <remnant traffic distribution> <option> |
                        ASTC = <asymmetric through connection> <option> |
                        APRI = <address presentation restricted information> <option> |
                        ACOR = <restricts sending of additional connected number> <option>
                        |
                        RDR = <restricts sending of redirection number> <option> |
                        RNPR = <redirecting number presentation restriction> <option> |
                        RFCL = <restricted facilities> <option> |
                        ICLI = <international default CLI> <option> |
                        PLOCK = <preferred interexchange carrier lock> <option> |
                        CHRN = <charge number for the circuit group> <option> |
                        HB = <hot billing> <option> |
                        CCGR = <number of copied circuit group> |
                        ATV = <digital attenuation value> <option> |
                        EOS = <end of selection analysis result group index> <option> |
                        UPDR = <user plane destination reference id> |
                        ETFO = <ETFO capability>
                        <option> ];
                    """
                    if str(dataframe[UPDR][index]) != "nan":
                        mml_command = "ZRCM:"
                        mml_command = Core.formar_mml(mml_command, parametro="CGR",valor=dataframe[CGR][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPDR",valor=dataframe[UPDR][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1


                    # RCA ADD CIRCUITS TO CIRCUIT GROUP
                    # ZRCA:CGR=2602:CIC=0&&30:UNIT=GISU:;
                    """
                        RCA: ( NCGR = <circuit group name> |
                        CGR = <circuit group number> ) :
                        BICC (block 2, 3)
                        [ CIC = <Call Instance Code> ] :
                        (block 3)
                        [ UNIT = <unit type> |
                        INDEX = <unit index> ] ;
                        CAS (block 2)
                        [ CRCT = <circuit(s)> |
                        ORD = <hunting ordinal number> |
                        CTRL = <control of circuit> |
                        REV = <circuits in reverse order> |
                        ORDSTEP = <step of added circuits' ord> ] :
                        CCS (block 2, 3 and 4)
                        [ CRCT = <circuit(s)> |
                        CRCTSTEP = <step of circuits> ] :
                        IF FREECIC OFF (block 3)
                        [ CCSPCM = <number of pcm system> ]
                        IF FREECIC ON (block 3)
                        [ CIC = <circuit identification code> |
                        CICDIR = <direction of cic> |
                        CICSTEP = <step of cic> ] :
                        IF NO METHOD (block 4)
                        [ HGR = <hunting group> |
                        ORD = <hunting ordinal number> |
                        CTRL = <control of circuit> |
                        REV = <circuits in reverse order> ] ;
                        ECCS (block 2, 3, 4, 5)
                        [ TERMID = <termination id(s)> |
                        CRCTSTEP = <step of circuits> ] :
                        IF FREECIC OFF (block 3)
                        [ CCSPCM = <number of pcm system> ]
                        IF FREECIC ON (block 3)
                        [ CIC = <circuit identification code> |
                        CICDIR = <direction of cic> |
                        CICSTEP = <step of cic> ] :
                        (block 4)
                        [ UNIT = <unit type> |
                        INDEX = <unit index> ] ;
                        IF NO METHOD (block 4)
                        [ HGR = <hunting group> |
                        ORD = <hunting ordinal number> |
                        CTRL = <control of circuit> |
                        REV = <circuits in reverse order> ]:
                        IF NO METHOD (block 5)
                        [ UNIT = <unit type> |
                        INDEX = <unit index> ] ;
                        DCS (block 2)
                        [ CRCT = <circuit(s)> |
                        ORD = <hunting ordinal number> |
                        CTRL = <control of circuit> |
                        DCS = <name of the D-channel system> ] ;
                        SPE (block 2)
                        [ CRCT = <circuit(s)> ] ;
                        SPE USE = INTC (block 2,3)
                        [ CRCT = <circuit(s)> ]:
                        [ TERMPCM = <termination pcm> ] ;
                        SPE USE = OLCM or EOLCM (block 2)
                        [ TERMID = <termination id(s)> ] ;
                        TDMC (block 2, 3) (MSC Server)
                        [ TERMID = <termination id(s)> ]:
                        DPCM = <number of PCM at the destination MGW> ] ;
                        EDCS (block 2, 3) (MSC Server)
                        [ TERMID = <termination id(s)> |
                        ORD = <hunting ordinal number> |
                        CTRL = <control of circuit> |
                        DCS = <name of the D-channel system> ] ;
                        SIP (block 2, 3) (MSC Server)
                        [ AMOUNT = <Number of SIP VCRCTs to be reserved> ] :
                        (block 3)
                        [ UNIT = <unit type> |
                        INDEX = <unit index> ] ;
                    """
                    if tipo == "BICC":
                        if str(dataframe[TYPE][index]) == "nan":
                            mml_command = "ZRCA:"
                            mml_command = Core.formar_mml(mml_command,parametro="CGR", valor=dataframe[CGR][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="CIC", valor=dataframe[CIC][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="UNIT", valor=dataframe[UNIT][index],separador=":;",comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # ZRCC:TYPE=SPE,NCGR=TONES,CGR=152:HUNTED=N,::;
                    if dataframe[TYPE][index] == "SPE":
                        tipo = str(dataframe[TYPE][index])
                        mml_command = "ZRCC:"
                        mml_command = Core.formar_mml(mml_command,parametro="TYPE", valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="NCGR", valor=dataframe[NCGR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="CGR", valor=dataframe[CGR][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="HUNTED", valor=dataframe[HUNTED][index],separador=",::;",comillas="")
                        mml.append(mml_command)
                        cont+=1


                    # ADD CIRCUITS TO CIRCUIT GROUP:
                    # ZRCA:CGR=152:CRCT=0-1&&-31:;
                    if tipo == "SPE":
                        if str(dataframe[TYPE][index]) == "nan":
                            mml_command = "ZRCA:"
                            mml_command = Core.formar_mml(mml_command, parametro="CGR",valor=dataframe[CGR][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="CRCT",valor=dataframe[CRCT][index],separador=":;",comillas="")
                            mml.append(mml_command)
                            cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
