from core import *

class Digit_Analyses(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['analysis_trees', 'emergency_and_service_numbers', 'extended_preanalysis',
                 'extended_preanalysis_final_res', 'imsi_analysis', 'preanalysis']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "analysis_trees":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                 RI - Digit Analysis Interrogation (DN986788)
            #                 RD - Digit Analysis Handling      (DN986764)
            # RII INTERROGATE DIGIT ANALYSES   :   ZRII:TREE=2,TON=INT,ATYPE=N,DIG=004141&&-4;
            # RDK MASS-CREATE DIGIT ANALYSES   :   ZRDK:TREE=2,ATYPE=N,TON=INT,DIG=004141&&-4,NDEST=TIGOLDI,:;
            # RDK MASS-CREATE DIGIT ANALYSES   :   ZRDK:TREE=130,ATYPE=N,TON=SUB,DIG=B222,TCN=2,:;
            ##################################################################################################

            print(colored("Documento ZRII MML Commands a usar: DN986788","green"))
            print(colored("Documento ZRDK MML Commands a usar: DN986764","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'DIGITS', 'ANALYSIS_TREE', 'CHARGING_ANALYSIS_CONTROL',
                      'TYPE_OF_NUMBER', 'ANALYSIS_TYPE', 'NAME_OF_DESTINATION', 'TIME_CONTROL_NUMBER' ]

            DIG= llaves[2]
            TREE= llaves[3]
            CHARGING_ANALYSIS_CONTROL= llaves[4]
            TON= llaves[5]
            ATYPE= llaves[6]
            NDEST= llaves[7]
            TCN= llaves[8]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():
                    # ZRII:TREE=2,TON=INT,ATYPE=N,DIG=004141&&-4;
                    """
                        RII: [ [ NCGR = <circuit group name> |
                        CGR = <circuit group number> |
                        TREE = <analysis tree number>... ] |
                        <all circuit groups> def ] ,
                        [ DIG = [ <digits> | <no digits> def ] ] |<all digits> def ,
                        [ ATYPE = [ <analysis type> | N def ] ] ,
                        [ TON = [ <type of number> | <all types of number> def ] ] ;
                    """
                    if str(dataframe[TREE][index]) != "nan" :
                        mml_command_activate = "ZRII:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ATYPE",valor=dataframe[ATYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="DIG",valor=dataframe[DIG][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRDK:TREE=2,  ATYPE=N,TON=INT,DIG=004141&&-4,NDEST=TIGOLDI,:;
                    # ZRDK:TREE=130,ATYPE=N,TON=SUB,DIG=B222,TCN=2,:;
                    """
                        RDK : DIG = <digits> ... ,
                        TREE = <analysis tree> ,
                        [ ATYPE = [ <analysis type> | N def ] |
                        TON = [ <type of number> | SUB def ] ] ...
                        NDEST = <name of destination>, TCN = <time control number> ;
                    """
                    if str(dataframe[TREE][index]) != "nan":
                        mml_command = "ZRDK:"
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATYPE",valor=dataframe[ATYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIG",valor=dataframe[DIG][index],separador=",", comillas="")
                        if str(dataframe[NDEST][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",:;", comillas="")
                        else:
                            mml_command = Core.formar_mml(mml_command, parametro="TCN",valor=dataframe[TCN][index],separador=",:;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "emergency_and_service_numbers":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #       RU - Area Service Number Handling
            # RUI INTERROGATE AREA SERVICE NUMBER   :   ZRUI:RZ=2,ST=0;
            # RUA ADD AREA SERVICE NUMBER           :   ZRUA:SN=6078850011,ST=0,RZ=2,TREE=2,TON=N,CI=N,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986873","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'ROUTING_ZONE_-RZ-', 'EMERGENCY_CATEGORY-EC-',
                      'SERVICE_TYPE_-ST-', 'SERVICE_NUMBER_-SN-', 'ANALYSIS_TREE_-TREE-',
                      'DEFAULT_DIALED_DIGITS_-DEFDIG-', 'TYPE_OF_NUMBER_-TON-',
                      'LOCATION_AREA_CODE_-LAC-', 'CELL_IDENTITY_-CI-',  'SERVICE_NUMBER_INDEX']

            RZ = llaves[2]
            EC = llaves[3]
            ST = llaves[4]
            SN = llaves[5]
            TREE = llaves[6]
            DEFDIG = llaves[7]
            TON = llaves[8]
            LAC = llaves[9]
            CI = llaves[10]
            SERVICE_NUMBER_INDEX= llaves[11]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRUI:RZ=2,ST=0;
                    """
                        RUI:[SN=<area service number>|<all>def|
                        RZ=<routing zone>|
                        ST=<service type>]...;
                    """
                    if str(dataframe[RZ][index]) != "nan" :
                        mml_command_activate = "ZRUI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SN",valor=dataframe[SN][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="RZ",valor=dataframe[RZ][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ST",valor=dataframe[ST][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRUA:SN=6078850011,ST=0,RZ=2,TREE=2,TON=N,CI=N,:;
                    """
                        RUA:SN=<area service number>,
                        ST=<service type>,
                        RZ=<routing zone>,
                        [TREE=<analysis tree in CM>,
                        TON=<type of number>|N def,
                        LAC=<add location area code><option>|N def,
                        CI=<add cell identity><option>|N def]...;
                    """
                    if str(dataframe[RZ][index]) != "nan":
                        mml_command = "ZRUA:"
                        mml_command = Core.formar_mml(mml_command, parametro="SN",valor=dataframe[SN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ST",valor=dataframe[ST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RZ",valor=dataframe[RZ][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CI",valor=dataframe[CI][index],separador=",:;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'imsi_analysis':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                         CF - MSC/VLR Digit Analysis Handling
            # CFI INTERROGATE ANALYSIS   :   ZCFI:TYPE=IMSI:DIG=20201:ALL:;
            # CFC CREATE IMSI NUMBER ANALYSIS   :
            # ZCFC:IMSI=20201,IMSIINDIC=3,PLMN=COSMOTE_GRECIA,TOA=GT,:NP=E214,TON=INT,SRD=1,NRD=5,SAD=1,DIA=3097:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986207","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'IMSI', 'PLMN', 'IMSI_INDICATOR_-IMSIINDIC-',
                      'TYPE_OF_ADDRESS_-TOA-', 'NETWORK_-NI-', 'SIGNALLING_POINT_CODE_-SPC-',
                      'TYPE_OF_NUMBER_-TON-', 'NUMBERING_PLAN_-NP-', 'START_POINT_OF_DIGITS_TO_BE_REMOVED_-SRD-',
                      'NUMBER_OF_DIGITS_TO_BE_REMOVED_-NRD-', 'START_POINT_OF_DIGITS_TO_BE_ADDED_-SAD-',
                      'DIGITS_TO_BE_ADDED_-DIA-', 'ADD_IMSI_INDICATOR_-ADDIMSIIND-']

            IMSI= llaves[2]
            PLMN= llaves[3]
            IMSIINDIC = llaves[4]
            TOA = llaves[5]
            NI = llaves[6]
            SPC = llaves[7]
            TON = llaves[8]
            NP = llaves[9]
            SRD = llaves[10]
            NRD = llaves[11]
            SAD = llaves[12]
            DIA = llaves[13]
            ADDIMSIIND = llaves[14]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZCFI:TYPE=IMSI:DIG=20201:ALL:;
                    """
                        CFI: TYPE=[<analysis type> | IMSI def]: [DIG=[<digits>
                        | ALL def] | SSCODE=[<supplementary service code><option> | ALL
                        def SAP=[<service application prefix><option> | ALL def],
                        SAPTYPE=[<service application prefix type><option> | N def] | PID=[<protocol
                        identifier><option> | ALL def]|NUMBER=<Prevented number msisdn>|ALL def],TON=[<Type of
                        number>|INT def][<output format> | LIMITED def];
                    """
                    if str(dataframe[IMSI][index]) != "nan" :
                        mml_command_activate = "ZCFI:TYPE=IMSI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="DIG",valor=dataframe[IMSI][index],separador=":ALL:;	", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZCFC:IMSI=20201,IMSIINDIC=3,PLMN=COSMOTE_GRECIA,TOA=GT,:NP=E214,TON=INT,SRD=1,NRD=5,SAD=1,DIA=3097:;
                    """
                        CFC:IMSI=<digits>,[IMSIINDIC=<imsi indicator><option> |<0> def],
                        [ADDIMSIIND=<imsi indicator><option>],PLMN=<PLMN name>,TOA=[<type
                        of address>| <GT> def]:((NI=<network><option> | SPC=<signalling point code>
                        <option>)...|(TON=[<type of number> | <INT> def] | NP=[<numbering plan>
                        | <E212> def] | SRD=[<start point of digits to be removed> | <0>def] | NRD=
                        [<number of digits to be removed> | <0> def] |SAD=[<start point of digits
                        to be added | <0> def] | DIA=<digits to be added>)...);
                    """
                    if str(dataframe[IMSI][index]) != "nan":
                        mml_command = "ZCFC:"
                        mml_command = Core.formar_mml(mml_command, parametro="IMSI",valor=dataframe[IMSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSIINDIC",valor=dataframe[IMSIINDIC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PLMN",valor=dataframe[PLMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TOA",valor=dataframe[TOA][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NI",valor=dataframe[NI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPC",valor=dataframe[SPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP",valor=dataframe[NP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SRD",valor=dataframe[SRD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NRD",valor=dataframe[NRD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAD",valor=dataframe[SAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIA",valor=dataframe[DIA][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont


        elif hoja == '_extended_preanalysis':
            input()
            #-------------------------------# COMANDOS MML #-------------------------------#
            # EI - Network Location Area Address Handling
            # EIO OUTPUT NETWORK LOCATION AREA DATA   :   ZEIO:14000:;
            # EIA ADD LOCATION AREA TO NETWORK   :
            # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985792","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_SUBANALYSIS !', 'POSITION_OF_SUBANALYSIS', 'MODIFICATION_INSTRUCTIONS !',
                      'STATE_OF_SUBANALYSIS', 'ANALYSIS_CHAIN', 'NUMBER_ORIGIN_OR_DESTINATION_-NBR-', 'TYPE_OF_NUMBER_-TON-',
                      'DIGITS_-DIG-', 'INCOMING_CIRCUIT_GROUP_ORIGIN_INDICATOR_-IGOR-', 'INCOMING_CIRCUIT_GROUP_NUMBER_-INCGR-',
                      'CALLING_PARTY_ADDITIONAL_IMSI_INDICATOR_-ADDAIMSI-', 'REDIRECTING_PARTY_ADDITIONAL_IMSI_INDICATOR_-ADDRIMSI-',
                      'CALLING_PARTY_IMSI_INDICATOR_-AIMSI-', 'REDIRECTING_PARTY_IMSI_INDICATOR_-RIMSI-', 'CALLING_PARTY_ROUTING_CATEGORY_-AROUTC-',
                      'REDIRECTING_PARTY_ROUTING_CATEGORY_-RROUTC-',
                      'CALLING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-AADDRC-',
                      'REDIRECTING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-RADDRC-',
                      'CALLING_PARTY_CATEGORY_-ACAT-', 'REDIRECTING_PARTY_CATEGORY_-RCAT-',
                      'ROUTING_ZONE_INDEX_-RZI-', 'CARRIER_IDENTIFICATION_CODE_-CIC-',
                      'CELL_DEPENDENT_ROUTING_CATEGORY_-CDR-', 'LOCATION_AREA_CODE_-LAC-',
                      'CELL_IDENTITY_-CI-', 'CASE_INDICATOR_-CASE-', 'ROAMING_STATUS_-AROAM-',
                      'BACKBONE_NETWORK_CONNECTION_CHARACTERISTIC_-BNC-',
                      'ENHANCED_MULTI-LEVEL_PRECEDENCE_AND_PRE-EMPTION_-EMLPP-_INVOCATION_REQUEST_-EMLPPINV-',
                      'MS_PROVIDED_EMLPP_PRIORITY_LEVEL_-EMLPPMS-', 'EMERGENCY_INDICATOR_-EMERG-',
                      'EXACT_CALLING_PARTY_CATEGORY_ORIGIN_-EXACATOR-', 'EXACT_CALLING_PARTY_CATEGORY_-AEXCAT-',
                      'EXACT_REDIRECTED_PARTY_CATEGORY_-REXCAT-', 'O-CSI_PRESENCE_-OCSI-',
                      'SAME_CALLED_AND_CALLING_NUMBERS_-SAMENBRS-',      'CALL_BEARER_TYPE_-CBTYPE-',
                        'PLMN_SPECIFIC_SUPPLEMENTARY_SERVICE_CODE_-PSSSC-',
                        'NUMBER_OF_DIGITS_IN_CALLED_NUMBER_-CDNOD-',
                        'NUMBER_OF_DIGITS_IN_CALLING_NUMBER_-CLINOD-',
                        'NUMBER_OF_DIGITS_IN_REDIRECTING_NUMBER_-REDIRNOD-',
                        'REDIRECTING_PARTY_ROAMING_STATUS_-RROAM-',
                        'SEND_COMPLETE_STATUS_OF_CALLED_NUMBER_-CDCOMP-',
                        'IMSI_OF_THE_CALLING_SUBSCRIBER_-CGIMSI-',
                        'IMSI_OF_THE_REDIRECTING_SUBSCRIBER_-RGIMSI-',
                        'IN_DIALOG_STARTED_-INDIALOG-', 'SIMTYPE', 'EXCHMODE',
                        'INCOMING_SIGNALING_-SIGN-', 'REDIRECTING_INDICATOR_-REDIRIND-',
                        'SERVICE_INFORMATION_-SERVINFO-',
                        'REDIRECTING_NUMBER_PRESENCE_-RDNPRES-',
                        'PRE_MT_ROAMING_FORWARDING_INDICATION_-PREMTRF-',
                        'ATTRIBUTE_ANALYSED_-_OSSSC', 'ROAMING_NETWORK_INDEX_-RNI-',
                        'ROAMING_NETWORK_TYPE_-RNT-', 'RESULT_OF_ANALYSIS_-_RES !',
                        'RESULT_OF_ANALYSIS_-_ANA !', 'DEFAULT_RESULT_OF_ANALYSIS_-_DEFRES !',
                        'DEFAULT_RESULT_OF_ANALYSIS_-_DEFANA !',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKRES',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKANA',
                        'PACKET_SWITCHED_ACCESS_TYPE_-PSACCESS-',
                        'AREA_OF_PACKET_SWITCHED_LOCATION_-PSAREA-',
                        'CELL_OF_PACKET_SWITCHED_LOCATION_-PSCELL-',
                        'ICS_ORIGINATING_CALL_LIST_-ICSORIG-', 'INIMSCNF',
                        'EMERGENCY_CATEGORY_-EMERCAT-', 'ALPHANUMERIC_CLI_-ALNUMCLI-',
                        'ORIG_ID_PRESENTAION_TREATMENT_-OIPTREAT-', 'CUSTOM_PARA1_NAME',
                        'CUSTOM_PARA1_VALUE', 'CUSTOM_PARA2_NAME', 'CUSTOM_PARA2_VALUE',
                        'CUSTOM_PARA3_NAME', 'CUSTOM_PARA3_VALUE', 'CUSTOM_PARA4_NAME',
                        'CUSTOM_PARA4_VALUE', 'REMARKS', 'Unnamed: 81']

            NAME_OF_SUBANALYSIS= llaves[2]
            POSITION_OF_SUBANALYSIS= llaves[3]
            MODIFICATION_INSTRUCTIONS= llaves[4]
            STATE_OF_SUBANALYSIS= llaves[5]
            ANALYSIS_CHAIN= llaves[6]
            NBR = llaves[7]
            TON = llaves[8]
            DIG = llaves[9]
            IGOR = llaves[10]
            INCGR = llaves[11]
            ADDAIMSI = llaves[12]
            ADDRIMSI = llaves[13]
            AIMSI = llaves[14]
            RIMSI = llaves[15]
            AROUTC = llaves[16]
            RROUTC = llaves[17]
            AADDRC = llaves[18]
            RADDRC = llaves[19]
            ACAT = llaves[20]
            RCAT = llaves[21]
            RZI = llaves[22]
            CIC = llaves[23]
            CDR = llaves[24]
            LAC = llaves[25]
            CI = llaves[26]
            CASE = llaves[27]
            AROAM = llaves[28]
            BNC = llaves[29]
            EMLPPINV = llaves[30]
            EMLPPMS = llaves[31]
            EMERG = llaves[32]
            EXACATOR = llaves[33]
            AEXCAT = llaves[34]
            REXCAT = llaves[35]
            OCSI = llaves[36]
            SAMENBRS = llaves[37]
            CBTYPE = llaves[38]
            PSSSC = llaves[39]
            CDNOD = llaves[40]
            CLINOD = llaves[41]
            REDIRNOD = llaves[42]
            RROAM = llaves[43]
            CDCOMP = llaves[44]
            CGIMSI = llaves[45]
            RGIMSI = llaves[46]
            INDIALOG = llaves[47]
            SIMTYPE= llaves[48]
            EXCHMODE= llaves[49]
            SIGN = llaves[50]
            REDIRIND = llaves[51]
            SERVINFO = llaves[52]
            RDNPRES = llaves[53]
            PREMTRF = llaves[54]
            ATTRIBUTE_ANALYSED_ = llaves[55]
            RNI = llaves[56]
            RNT = llaves[57]
            RESULT_OF_ANALYSIS_ = llaves[58]
            RESULT_OF_ANALYSIS_ = llaves[59]
            DEFAULT_RESULT_OF_ANALYSIS_ = llaves[60]
            DEFAULT_RESULT_OF_ANALYSIS_ = llaves[61]
            RESULT_OF_UNKNOWN_ATTRIBUTE_ = llaves[62]
            RESULT_OF_UNKNOWN_ATTRIBUTE_ = llaves[63]
            PSACCESS = llaves[64]
            PSAREA = llaves[65]
            PSCELL = llaves[66]
            ICSORIG = llaves[67]
            INIMSCNF= llaves[68]
            EMERCAT = llaves[69]
            ALNUMCLI = llaves[70]
            OIPTREAT = llaves[71]


            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZEIO:14000:;
                    if str(dataframe[LAC][index]) != "nan" :
                        mml_command_activate = "ZEIO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[LAC][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;
                    if str( dataframe[LAC][index] ) != "nan" :
                        mml_command = "ZEIA:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LAC][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MISDN",valor=dataframe[MISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNA",valor=dataframe[MNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VISDN",valor=dataframe[VISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VNA",valor=dataframe[VNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLRS",valor=dataframe[VLRS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRA",valor=dataframe[TRA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSC",valor=dataframe[IMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CID",valor=dataframe[CID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",:;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == '_extended_preanalysis_final_res':
            input()
            #-------------------------------# COMANDOS MML #-------------------------------#
            # EI - Network Location Area Address Handling
            # EIO OUTPUT NETWORK LOCATION AREA DATA   :   ZEIO:14000:;
            # EIA ADD LOCATION AREA TO NETWORK   :
            # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985792","green"))

            llaves = ['LOCATION_AREA_CODE', 'MSC_-_MSC_ISDN_NUMBER_-MISDN-', 'MSC_-_NATURE_OF_ADDRESS_-MNA-', 'VLR_-_VLR_ISDN_NUMBER_-VISDN-',
                      'VLR_-_NATURE_OF_ADDRESS_-VNA-', 'VLR_INQUIRY_ALLOWED_-VLRS-', 'CALL_TRACING_ALLOWED_-TRA-',
                      'INTER_MSC_HANDOVER_ALLOWED_-IMSC-', 'CELL_IDENTIFICATION_METHOD_-CID-', 'BSSAP_VERSION_-VER-',
                      'MOBILE_COUNTRY_CODE_-MCC-', 'MOBILE_NETWORK_CODE_-MNC-', 'INCLUDE_IN_POOL_CONCEPT_-INC-']

            LAC   = llaves[0]
            MISDN = llaves[1]
            MNA   = llaves[2]
            VISDN = llaves[3]
            VNA   = llaves[4]
            VLRS  = llaves[5]
            TRA   = llaves[6]
            IMSC  = llaves[7]
            CID   = llaves[8]
            VER   = llaves[9]
            MCC   = llaves[10]
            MNC   = llaves[11]
            INC   = llaves[12]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZEIO:14000:;
                    if str(dataframe[LAC][index]) != "nan" :
                        mml_command_activate = "ZEIO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[LAC][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;
                    if str( dataframe[LAC][index] ) != "nan" :
                        mml_command = "ZEIA:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LAC][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MISDN",valor=dataframe[MISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNA",valor=dataframe[MNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VISDN",valor=dataframe[VISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VNA",valor=dataframe[VNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLRS",valor=dataframe[VLRS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRA",valor=dataframe[TRA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSC",valor=dataframe[IMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CID",valor=dataframe[CID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",:;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == '_preanalysis':
            input()
            #-------------------------------# COMANDOS MML #-------------------------------#
            # EI - Network Location Area Address Handling
            # EIO OUTPUT NETWORK LOCATION AREA DATA   :   ZEIO:14000:;
            # EIA ADD LOCATION AREA TO NETWORK   :
            # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985792","green"))

            llaves = ['LOCATION_AREA_CODE', 'MSC_-_MSC_ISDN_NUMBER_-MISDN-', 'MSC_-_NATURE_OF_ADDRESS_-MNA-', 'VLR_-_VLR_ISDN_NUMBER_-VISDN-',
                      'VLR_-_NATURE_OF_ADDRESS_-VNA-', 'VLR_INQUIRY_ALLOWED_-VLRS-', 'CALL_TRACING_ALLOWED_-TRA-',
                      'INTER_MSC_HANDOVER_ALLOWED_-IMSC-', 'CELL_IDENTIFICATION_METHOD_-CID-', 'BSSAP_VERSION_-VER-',
                      'MOBILE_COUNTRY_CODE_-MCC-', 'MOBILE_NETWORK_CODE_-MNC-', 'INCLUDE_IN_POOL_CONCEPT_-INC-']

            LAC   = llaves[0]
            MISDN = llaves[1]
            MNA   = llaves[2]
            VISDN = llaves[3]
            VNA   = llaves[4]
            VLRS  = llaves[5]
            TRA   = llaves[6]
            IMSC  = llaves[7]
            CID   = llaves[8]
            VER   = llaves[9]
            MCC   = llaves[10]
            MNC   = llaves[11]
            INC   = llaves[12]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZEIO:14000:;
                    if str(dataframe[LAC][index]) != "nan" :
                        mml_command_activate = "ZEIO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[LAC][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;
                    if str( dataframe[LAC][index] ) != "nan" :
                        mml_command = "ZEIA:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LAC][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MISDN",valor=dataframe[MISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNA",valor=dataframe[MNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VISDN",valor=dataframe[VISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VNA",valor=dataframe[VNA][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLRS",valor=dataframe[VLRS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRA",valor=dataframe[TRA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSC",valor=dataframe[IMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CID",valor=dataframe[CID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",:;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
        return 0
