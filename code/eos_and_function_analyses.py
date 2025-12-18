"""
Esta clase maneja las hojas relacionadas a la tarificacion.
"""

from core import *

class Eos_and_Function_Analyses(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['end_of_selection_eos', 'eos_attribute_final_result', 'eos_attribute_subanalysis']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #print(dataframe.keys())
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "end_of_selection_eos":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                        RX - End-of-Selection and Function Analysis Handling
            # RXI INTERROGATE ANALYSIS  :   ZRXI:RESGR=0,CAUSE=0,;
            # RXC CREATE ANALYSIS       :   ZRXC:0:ALL,STOP::::;
            # RXM MODIFY ANALYSIS       :   ZRXM:0:0:STOP,,,,,,,,,,:INDP=;
            ##################################################################################################

            print(colored("Documento ZRII MML Commands a usar: DN986904","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CAUSE_CODE', 'RESULT_GROUP',
                      'ANALYSIS_RESULT_IDENTIFIER', 'NUMBER_OF_REATTEMPTS',
                      'ACTION_AFTER_REATTEMPS', 'CM_ANALYSIS_TREE', 'CHARGING_ORIGIN',
                      'NOTIFICATION', 'TIMESLOT_OF_SIGNAL_TONE', 'ANNOUNCEMENT_NUMBER',
                      'ANNOUNCEMENT_CHARGING', 'FORWARD_RELEASE', 'NEW_CAUSE_CODE',
                      'CORE_INAP_DETECTION_POINT_-INDP-', 'MGW_OVERLOAD_CONGESTION',
                      'EXCHANGE_NODE_TYPE']

            CAUSE= llaves[2]
            RESGR= llaves[3]
            ANALYSIS_RESULT_IDENTIFIER= llaves[4]
            NUMBER_OF_REATTEMPTS= llaves[5]
            ACTION_AFTER_REATTEMPS= llaves[6]
            CM_ANALYSIS_TREE= llaves[7]
            CHARGING_ORIGIN= llaves[8]
            NOTIFICATION= llaves[9]
            TIMESLOT_OF_SIGNAL_TONE= llaves[10]
            ANNOUNCEMENT_NUMBER= llaves[11]
            ANNOUNCEMENT_CHARGING= llaves[12]
            FORWARD_RELEASE= llaves[13]
            NEW_CAUSE_CODE= llaves[14]
            INDP = llaves[15]
            MGW_OVERLOAD_CONGESTION= llaves[16]
            EXCHANGE_NODE_TYPE= llaves[17]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRXI:RESGR=0,CAUSE=0,;
                    """
                        RXI:
                        RESGR = <result group>,
                        [CAUSE = <cause code> | <all> def];
                    """
                    if str(dataframe[CAUSE][index]) != "nan":
                        mml_command_activate = "ZRXI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="RESGR",valor=dataframe[RESGR][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CAUSE",valor=dataframe[CAUSE][index],separador=",;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRXC:0:ALL,STOP::::;
                    """
                        RXC:
                        <cause code>:
                        ( <result group>,
                        <analysis result identifier>,
                        [<number of reattempts> <option>,
                        <action after reattempts> <option>,
                        <CM analysis tree>,
                        <charging origin>,
                        <notification info>,
                        <timeslot of the signal tone>,
                        <announcement number>,
                        <announcement charging>,
                        <forward release info>,
                        <new cause code>,
                        <MGW overload congestion>]... )...1-4;
                    """
                    if str(dataframe[CAUSE][index]) != "nan" :
                        cont+=1
                        mml_command = "ZGTC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CAUSE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[RESGR][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANALYSIS_RESULT_IDENTIFIER][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NUMBER_OF_REATTEMPTS][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ACTION_AFTER_REATTEMPS][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CM_ANALYSIS_TREE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CHARGING_ORIGIN][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NOTIFICATION][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TIMESLOT_OF_SIGNAL_TONE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANNOUNCEMENT_NUMBER][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANNOUNCEMENT_CHARGING][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[FORWARD_RELEASE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NEW_CAUSE_CODE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MGW_OVERLOAD_CONGESTION][index] , separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZRXM:0:0:STOP,,,,,,,,,,:INDP=;
                    """
                        RXM:
                        <result group>:
                        <cause code>,
                        [<exchange node type>]:
                        [ <’analysis result identifier’>,
                        <number of reattempts> <option>,
                        <action after reattempts> <option>,
                        <CM analysis tree>,
                        <charging origin>,
                        <notification info>,
                        <timeslot of the signal tone>,
                        <announcement number>,
                        <announcement charging>,
                        <forward release info>,
                        <new cause code>,
                        <MGW overload congestion> ]...:
                        [INDP = <IN detection point> <option>];
                    """
                    if str(dataframe[CAUSE][index]) != "nan":
                        cont+=1
                        mml_command = "ZGTM:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[RESGR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CAUSE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[EXCHANGE_NODE_TYPE][index] , separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANALYSIS_RESULT_IDENTIFIER][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NUMBER_OF_REATTEMPTS][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ACTION_AFTER_REATTEMPS][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CM_ANALYSIS_TREE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CHARGING_ORIGIN][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NOTIFICATION][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TIMESLOT_OF_SIGNAL_TONE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANNOUNCEMENT_NUMBER][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANNOUNCEMENT_CHARGING][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[FORWARD_RELEASE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NEW_CAUSE_CODE][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MGW_OVERLOAD_CONGESTION][index] , separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INDP", valor=dataframe[INDP][index] , separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CREAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "REVISAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "eos_attribute_final_result":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #       RQ - Attribute Analysis Handling
            # RQK, RQG, RQT
            # RQQ INTERROGATE FINAL RESULT(S)   :   ZRQQ:EOS,CFAVANT:;
            # RQK CREATE EOS RESULT   :   ZRQK:CFAVANT,CMANAL:ANNUM=,ANCHA=,NOTIF=N,TREE=211,CORG=0,:;
            # RQG MODIFY EOS RESULT   :   ZRQG:CFAVANT,,CMANAL:TONE=#,:;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN0976468","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_FINAL_RESULT', 'MAIN_RESULT',
                      'TIMESLOT_OF_TONE_-TONE-', 'ANNOUNCEMENT_NUMBER_-ANNUM-',
                      'CHARGEABLE_ANNOUNCEMENT_-ANCHA-', 'NOTIFICATION_-NOTIF-',
                      'IN_DETECTION_POINT_-INDP-', 'DIGIT_ANALYSIS_TREE_-TREE-',
                      'CHARGING_ORIGIN_-CORG-', 'CAUSE_CODE_-CAUSE-',
                      'FORWARD_RELEASE_-FREL-', 'AUTOMATIC_RE-ROUTING_-ARR-',
                      'MEDIA_GATEWAY_OVERLOAD_CONGESTION_-MGWOC-',
                      'ORIGINAL_DIALLING_CLASS_-ODC-', 'NUMBER_OF_REATTEMPTS_-NUMREATT-',
                      'ACTION_AFTER_REATTEMPTS_-ACTREATT-',
                      'ELAPSED_TIME_IN_SECONDS_BETWEEN_REATTEMPTS_-TMBWREAT-',
                      'IN_DETECTION_POINT_IN_CASE_OF_ACTION_AFTER_REATTEMPTS_-INDP2-',
                      'ORIGINAL_DIALLING_CLASS_IN_CASE_OF_ACTION_AFTER_REATTEMPTS_-OD2-',
                      'PREFIX_FOR_OPTIMIZED_IWF_HANDLING_FOR_TRANSP_V32V110_DATA_CALLS_-OIPTV32V110-',
                      'OPTIMIZED_IWF_HANDLING_FOR_TRANSP_V32_V110_DATA_ALLS_-OIWTV32V110-',
                      'BARRTREE']

            NAME_OF_FINAL_RESULT= llaves[2]
            MAIN_RESULT= llaves[3]
            TONE = llaves[4]
            ANNUM = llaves[5]
            ANCHA = llaves[6]
            NOTIF = llaves[7]
            INDP = llaves[8]
            TREE = llaves[9]
            CORG = llaves[10]
            CAUSE = llaves[11]
            FREL = llaves[12]
            ARR = llaves[13]
            MGWOC = llaves[14]
            ODC = llaves[15]
            NUMREATT = llaves[16]
            ACTREATT = llaves[17]
            TMBWREAT = llaves[18]
            INDP2 = llaves[19]
            OD2 = llaves[20]
            OIPTV32V110 = llaves[21]
            OIWTV32V110 = llaves[22]
            BARRTREE= llaves[23]


            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRQQ:EOS,CFAVANT:;
                    """
                        RQQ: ( AIF | CHA | EOS | ROU | IN | SERV ) ,
                        [ <name of final result> | <all> def ] ;
                    """
                    if str(dataframe[NAME_OF_FINAL_RESULT][index]) != "nan":
                        mml_command_activate = "ZRQQ:EOS,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # Creando attribute final result segun opcion: CMANAL, ALTROU, REPEAT, STOP
                    # CMANAL: ZRQK:ANN271E,CMANAL:ANNUM=271,ANCHA=CG,NOTIF=N,TREE=48,CORG=0,:;
                    """
                        RQK: <name of final result>,
                            CMANAL: ( [ TREE = <digit analysis tree>,
                            CORG = <charging origin> ] |
                            [ TONE = <timeslot of tone> | # def ] |
                            [ [ ANNUM = <announcement number> | # def ],
                            [ ANCHA = <charging information> | # def ] ] |
                            [ NOTIF = Y | N def ] |
                            [ ODC = <original dialling class> ] )... ;
                    """
                    if str(dataframe[MAIN_RESULT][index]) == "CMANAL":
                        mml_command = "ZRQK:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MAIN_RESULT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CORG",valor=dataframe[CORG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TONE",valor=dataframe[TONE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANNUM",valor=dataframe[ANNUM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANCHA",valor=dataframe[ANCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOTIF",valor=dataframe[NOTIF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ALTROU : ZRQK:NOPRICAL,ALTROU:INDP=#,ARR=N,MGWOC=N;
                    """
                        RQK: <name of final result>,
                            ALTROU: [ INDP = <IN Detection point> | # def ] <option> |
                            [ ODC = <original dialling class> ] <option> |
                            [ ARR = Y | N def ] <option> |
                            [ MGWOC = Y | N def ] )... ;
                    """
                    if str(dataframe[MAIN_RESULT][index]) == "ALTROU":
                        mml_command = "ZRQK:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_FINAL_RESULT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MAIN_RESULT][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INDP", valor=dataframe[INDP][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=";", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARR", valor=dataframe[ARR][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MGWOC", valor=dataframe[MGWOC][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # REPEAT : ZRQK:PRICALL,REPEAT:INDP=#,;
                    """
                        RQG: <name of final result> ,
                        [ <new name of final result> | <old name> def ] ,
                            REPEAT: [ INDP = <IN Detection point> | <no changes> def ] <option> ,
                            [ ODC = <original dialling class> ] ,
                            [ NUMREATT = <number of reattepmts> ] | <no changes> def <option>,
                            [ TMBWREAT = <time between reattepmts> ] | <no changes> def <option>,
                            [ ACTREATT = <action after reattempts> | <no changes> def <option>
                    """
                    if str(dataframe[MAIN_RESULT][index]) == "REPEAT":
                        mml_command = "ZRQK:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_FINAL_RESULT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MAIN_RESULT][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INDP",valor=dataframe[INDP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NUMREATT",valor=dataframe[NUMREATT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMBWREAT",valor=dataframe[TMBWREAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACTREATT",valor=dataframe[ACTREATT][index],separador="::::;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # STOP : ZRQG:STOPCALL,,STOP:TONE=3,NOTIF=N,INDP=#,FREL=N,ARR=N;
                    """
                        RQK: <name of final result>,
                            STOP: ( [ TONE = <timeslot of tone> | # def ] |
                            [ [ ANNUM = <announcement number> | # def ],
                            [ ANCHA = <charging information> | # def ] ] |
                            [ NOTIF = Y | N def ] |
                            [ INDP = <IN Detection point> | # def ] <option> |
                            [ [ CAUSE = <cause code> | # def ] |
                            [ FREL = Y | N def ] ] |
                            [ ODC = <original dialling class> ] <option> |
                            [ ARR = Y | N def ] <option> )... ;
                    """
                    if str(dataframe[MAIN_RESULT][index]) == "STOP":
                        mml_command = "ZRQK:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_FINAL_RESULT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MAIN_RESULT][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TONE",valor=dataframe[TONE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANNUM",valor=dataframe[ANNUM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANCHA",valor=dataframe[ANCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOTIF",valor=dataframe[NOTIF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INDP",valor=dataframe[INDP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CAUSE",valor=dataframe[CAUSE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FREL",valor=dataframe[FREL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARR",valor=dataframe[ARR][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'eos_attribute_subanalysis':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                        RQ - Attribute Analysis Handling
            # RQI INTERROGATE SUBANALYSIS      :   ZRQI:EOS:NAME=CAUSECK:;
            # RQC CREATE SUBANALYSIS           :   ZRQC:EOS,CAUSECK,START:CAUSE=2C:RES=MTRRRES,DEFRES=STOPCALL:UNKRES=STOPCALL:;
            # RQM MODIFY SUBANALYSIS           :   ZRQM:EOS,CAUSECK,ADD:VALUE=271,ANA=AIMSICK1:;
            # RQN CHANGE STATE OF SUBANALYSIS  :   ZRQN:EOS,TN,CAUSECK:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN0976468","green"))
            print(colored("EN PROCESO DE DESARROLLO","red"))

            llaves = ['Unnamed: 0', 'ACTION $', 'TYPE_OF_ATTRIBUTE_ANALYSIS',
                        'NAME_OF_SUBANALYSIS', 'MODIFICATION_INSTRUCTIONS',
                        'POSITION_OF_SUBANALYSIS', 'STATE_OF_SUBANALYSIS', 'NUMBER_-NBR-',
                        'TYPE_OF_NUMBER_-TON-', 'DIGITS_-DIG-', 'INCOMING_SIGNALLING_-SIGN-',
                        'DIGIT_ANALYSIS_TREE_-TREE-', 'CAUSE_CODE_-CAUSE-',
                        'CALLING_PARTY_CATEGORY_-ACAT-',
                        'CALLING_PARTY_ROUTING_CATEGORY_-AROUTC-',
                        'INCOMING_CIRCUIT_GROUP_ORIGIN_INDICATOR_-IGOR-',
                        'CALL_BEARER_TYPE_-CBTYPE-', 'EXACT_CALLING_PARTY_CATEGORY_-AEXCAT-',
                        'REDIRECTING_PARTY_ROUTING_CATEGORY_-RROUTC-',
                        'CELL_DEPENDENT_ROUTING_CATEGORY_-CDR-', 'CHANNEL_TYPE_-CHTYPE-',
                        'CALLING_PARTY_IMSI_INDICATOR_-AIMSI-',
                        'REDIRECTING_PARTY_IMSI_INDICATOR_-RIMSI-',
                        'CALLED_PARTY_ROUTING_CATEGORY_-BROUTC-',
                        'PHASE_OF_INCOMING_SIGNALLING_-PHASE-',
                        'CALLING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-AADDRC-',
                        'CALLED_PARTY_ADDITIONAL_ROUTING_CATEGORY_-BADDRC-',
                        'REDIRECTING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-RADDRC-',
                        'CALLING_PARTY_EMLPP_PRIORITY_-AEMLPP-',
                        'BACKBONE_NETWORK_CONNECTION_CHARACTERISTIC_-BNC-',
                        'CARRIER_IDENTIFICATION_CODE_-CIC-', 'CARRIER_SELECTION_-CS-',
                        'NUMBER_PORTABILITY_STATUS_-NPS-', 'ORIGINAL_DIALLING_CLASS_-ODC-',
                        'REANALYSIS_CHOICE_-REANA-',
                        'LOCAL_BEARER_CONTROL_UNIT_IDENTIFIER_-LBCUID-',
                        'PLMN_SPECIFIC_SUPPLEMENTARY_SERVICE_CODES_-OSSS-',
                        'T-CSI_SERVICE_KEY_IDENTIFIER_-TCSISKEY-',
                        'CONNECT_AFTER_SCP_RELEASE_IDENTIFIER_-CASR-',
                        'WIDEBAND_AMR_CAPABILITY_-WBAMR-',
                        'NUMBER_OF_DIGITS_IN_CALLING_NUMBER_-CLINOD-',
                        'NUMBER_OF_DIGITS_IN_CALLED_NUMBER_-CDNOD-',
                        'SEND_COMPLETE_STATUS_OF_CALLED_NUMBER_-CDCOMP-',
                        'NUMBER_OF_DIGITS_IN_REDIRECTING_NUMBER_-REDIRNOD-',
                        'IMSI_OF_CALLING_SUBSCRIBER_-CGIMSI-',
                        'IMSI_OF_CALLED_SUBSCRIBER_-CDIMSI-',
                        'IMSI_OF_REDIRECTING_SUBSCRIBER_-RGIMSI-',
                        'IN_DIALOG_STARTED_-INDIALOG-',
                        'ADDITIONAL_CALLING_PARTY_IMSI_INDICATOR_-ADDAIMSI-', 'PSSSC',
                        'ADDITIONAL_CALLED_PARTY_IMSI_INDICATOR_-ADDBIMSI-',
                        'ADDITIONAL_REDIRECTING_PARTY_IMSI_INDICATOR_-ADDRIMSI-',
                        'CLASSMARK_REVISION_LEVEL_-CLMARK-', 'ACCESS_INFO_-ACCSINF-',
                        'ACCESS_INFORMATION_OF_THE_CALLED_SUBSCRIBER_-TACCSINF-',
                        'RESULT_OF_ANALYSIS_-_RES', 'RESULT_OF_ANALYSIS_-_ANA',
                        'TYPE_OF_THE_CALL_LEG_-LEGTYPE-',
                        'DEFAULT_RESULT_OF_ANALYSIS_-_DEFRES',
                        'DEFAULT_RESULT_OF_ANALYSIS_-_DEFANA',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKRES',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKANA',
                        'ICS_ORIGINATING_CALL_-ICSORIG-', 'ICS_TERMINATING_CALL_-ICSTERM-',
                        'EXTERNAL_CASUE_ON_RO_-ROEXTCAU-',
                        'CALLED_PARTY_IMSI_INDICATOR_-BIMSI-',
                        'OUTGOING_ROUTE_NUMBER_-ROUTNBR-']

            TYPE_OF_ATTRIBUTE_ANALYSIS= llaves[2]
            NAME= llaves[3]
            MODIFICATION_INSTRUCTIONS= llaves[4]
            POSITION_OF_SUBANALYSIS= llaves[5]
            STATE_OF_SUBANALYSIS= llaves[6]
            NBR = llaves[7]
            TON = llaves[8]
            DIG = llaves[9]
            SIGN = llaves[10]
            TREE = llaves[11]
            CAUSE = llaves[12]
            ACAT = llaves[13]
            AROUTC = llaves[14]
            IGOR = llaves[15]
            CBTYPE = llaves[16]
            AEXCAT = llaves[17]
            RROUTC = llaves[18]
            CDR = llaves[19]
            CHTYPE = llaves[20]
            AIMSI = llaves[21]
            RIMSI = llaves[22]
            BROUTC = llaves[23]
            PHASE = llaves[24]
            AADDRC = llaves[25]
            BADDRC = llaves[26]
            RADDRC = llaves[27]
            AEMLPP = llaves[28]
            BNC = llaves[29]
            CIC = llaves[30]
            CS = llaves[31]
            NPS = llaves[32]
            ODC = llaves[33]
            REANA = llaves[34]
            LBCUID = llaves[35]
            OSSS = llaves[36]
            TCSISKEY = llaves[37]
            CASR = llaves[38]
            WBAMR = llaves[39]
            CLINOD = llaves[40]
            CDNOD = llaves[41]
            CDCOMP = llaves[42]
            REDIRNOD = llaves[43]
            CGIMSI = llaves[44]
            CDIMSI = llaves[45]
            RGIMSI = llaves[46]
            INDIALOG = llaves[47]
            ADDAIMSI = llaves[48]
            PSSSC= llaves[49]
            ADDBIMSI = llaves[50]
            ADDRIMSI = llaves[51]
            CLMARK = llaves[52]
            ACCSINF = llaves[53]
            TACCSINF = llaves[54]
            RES = llaves[55]
            ANA = llaves[56]
            LEGTYPE = llaves[57]
            DEFRES = llaves[58]
            DEFANA = llaves[59]
            UNKRES = llaves[60]
            UNKANA = llaves[61]
            ICSORIG = llaves[62]
            ICSTERM = llaves[63]
            ROEXTCAU = llaves[64]
            BIMSI = llaves[65]
            ROUTNBR = llaves[66]


            if accion == "CREATE":
                mml = []
                mml_activate = []
                clase =""

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRQI:EOS:NAME=CAUSECK:;;
                    if str(dataframe[NAME][index] != clase):
                        clase = str(dataframe[NAME][index])
                        mml_command_activate = "ZRQI:EOS:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=":;;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # SUBANALYSIS: START, CONT,
                    # ZRQC:EOS,CAUSECK,START:CAUSE=2C:RES=MTRRRES,DEFRES=STOPCALL:UNKRES=STOPCALL:;
                    """
                    if str(dataframe[POSITION_OF_SUBANALYSIS][index]) == "START":
                        mml_command = " ZRQC:EOS,"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[POSITION_OF_SUBANALYSIS][index],separador=":", comillas="")
                        if str(dataframe[CHANGE_TIME][index]) != 'nan':
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHANGE_TIME][index],separador=",", comillas="")
                        else:
                            mml_command = Core.formar_mml(mml_command, parametro="",valor="", separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHARGE_RATE_INDEX][index],separador=";", comillas="")
                        mml.append(mml_command)
                    """

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
