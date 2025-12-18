"""
Esta clase maneja las hojas relacionadas a la enrutamiento.
"""

from core import *

class Routing(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['a_interf_attrib_final_result', 'a_interf_attrib_subanalysis_moc', 'a_interf_attrib_subanalysis_mtc',
                 'destinations', 'outgoing_call_barring_analysis', 'routes', 'routing_attribute_final_result',
                 'routing_attribute_subanalysis', 'special_routes__gsm_end_', 'special_routes__hlr_enquiry_',
                 'special_routes__inter_msc_ho_', 'special_routes__number_modif_', 'subdestinations', 'time_controlled_routing']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        # Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "a_interf_attrib_final_result":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #          RQ - Attribute Analysis Handling
            # RQQ INTERROGATE FINAL RESULT(S)   :   ZRQQ:AIF,MOCPRIOA:;
            # RQR CREATE A-INTERFACE RESULT     :   ZRQR:MOCPRIOA:PRIO=1,PCI=Y,QA=Y,PVI=Y,;
            #################################################################################

            print(colored("Documento ZRII MML Commands a usar: DN0976468","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_FINAL_RESULT',
                      'FINAL_RESULT_DATA_-_PRIORITY_-PRIO-',
                      'FINAL_RESULT_DATA_-_PRE-EMPTION_CAPABILITY_INDICATOR_-PCI-',
                      'FINAL_RESULT_DATA_-_QUEUING_ALLOWED_INDICATOR_-QA-',
                      'FINAL_RESULT_DATA_-_PRE-EMPTION_VULNERABILITY_INDICATOR_-PVI-',
                      'FINAL_RESULT_DATA_-_PREFERRED_TRAFFIC_CHANNEL_INDICATOR_-PTCH-',
                      'FINAL_RESULT_DATA_-_TREE_FOR_OUTGOIN_CALL_BARRING_ANALYSIS-OCBTREE-']

            FINAL_RESULT= llaves[2]
            PRIO = llaves[3]
            PCI = llaves[4]
            QA = llaves[5]
            PVI = llaves[6]
            PTCH = llaves[7]
            OCBTREE = llaves[8]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRQQ:AIF,MOCPRIOA:;
                    """
                        RQQ: ( AIF | CHA | EOS | ROU | IN | SERV ) ,
                        [ <name of final result> | <all> def ] ;
                    """
                    if str(dataframe[FINAL_RESULT][index]) != "nan":
                        mml_command_activate = "ZRQQ:AIF,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor=dataframe[FINAL_RESULT][index], separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRQR:MOCPRIOA:PRIO=1,PCI=Y,QA=Y,PVI=Y,;
                    """
                        RQR: <name of final result> :
                        [ PRIO = <priority | 0 def ],
                        [ PCI = Y | N def ],
                        [ QA = Y | N def ],
                        [ PVI = Y | N def ],
                        [ PTCH = FRO | FRP | HRP | FROPO | FRAMRHRPO | # def ];
                    """
                    if str(dataframe[FINAL_RESULT][index]) != "nan" :
                        mml_command = "ZRQR:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[FINAL_RESULT][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRIO", valor=dataframe[PRIO][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCI", valor=dataframe[PCI][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="QA",valor=dataframe[QA][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PVI", valor=dataframe[PVI][index] , separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PTCH", valor=dataframe[PTCH][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "destinations":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #       RI - Digit Analysis Interrogation
            #       RD - Digit Analysis Handling
            #       RM - Digit Analysis Modification
            # RIL INTERROGATE ANALYSIS COMPONENTS          :   ZRIL:NDEST=ANN0175;
            # RDE CREATE ANALYSIS COMPONENT                :   ZRDE:NDEST=ADDBC113CTR1,ALT=0:NSDEST=SPR2593,SDTYPE=A:NCHA=CHARGE,CORG=0:;
            # RMM MODIFY GENERAL DATA OF DESTINATION       :   ZRMM:NDEST=ANN0175:PA=N,SELO=A-P-D;
            # RMJ MODIFY ALTERNATIVE DATA OF DESTINATION   :   ZRMJ:NDEST=ANN0175,ALT=0:QA=N;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: INTERROGATE ANALYSIS COMPONENTS - DN986788","green"))
            print(colored("Documento MML Commands a usar: CREATE ANALYSIS COMPONENT - DN986764","green"))
            print(colored("Documento MML Commands a usar: Digit Analysis Modification - DN986807","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_DESTINATION_-NDEST-',
                    'DESTINATION_NUMBER_-DEST-', 'NEW_NAME_OF_DESTINATION_-NAME-',
                    'ALTERNATIVE_-ALT-', 'CHARGING_ORIGIN_-CORG-',
                    'TRANSMISSION_MEDIUM_REQUIREMENT_-TMR-', 'CHARGING_CASE_NAME_-NCHA-',
                    'NAME_OF_SUBDESTINATION_-NSDEST-', 'NUMBER_LENGTH_-NL-',
                    'OUTGOING_ROUTE_-ROU-', 'SUBSCRIBER_NUMBER_ANALYSIS_-SAN-',
                    'SPECIAL_ROUTE_-SPR-', 'ANNOUNCEMENT_IDENTIFIER_-ANN-',
                    'SERVICE_SET_-SSET-', 'PRE-CONNECTION_ANNOUNCEMENT_INDEX_-PCA-',
                    'CHARGEABILITY_OF_ANNOUNCEMENT_TO_A-SUBSCRIBER_-CANA-',
                    'SIGNALLING_SEQUENCE_TYPE_-SSQT-', 'CALL_TYPE_-CT-',
                    'SEIZURE_POINT_-SP-', 'SUBDESTINATION_TYPE_-SDTYPE-',
                    'MINIMUM_NUMBER_LENGTH_-MNL-',
                    'CHECKING_OF_ASSOCIATED_ANALYSES_-CHECK-',
                    'CHANGE_IN_NUMBERING_PLANNING_-CNP-', 'PRIORITY_CLASS_-PC-',
                    'EMERGENCY_CALL_-EC-', 'BRANCH_EXCHANGE_SERVICE_-PBX-',
                    'ACTIVATION_OF_PRE-CONNECTION_ANNOUNCEMENT_-PA-',
                    'INTERMEDIATE_ANNOUNCMENT_-IA-', 'ATTRIBUTE_INDEX_-ATTR-',
                    'MINIMUM_DIGIT_COUNT_-MDC-',
                    'ACTIVATION_OF_CHARGING_AREA_SENDING_-ACAS-',
                    'SELECTION_ORDER_OF_ALTERNATIVE_-SELO-',
                    'NUMBER_PORTABILITY_SERVICE_-NP-', 'LOAD_SHARING_MODE',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_0_-P00-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_1_-P01-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_2_-P02-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_3_-P03-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_4_-P04-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_5_-P05-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_6_-P06-',
                    'LOAD_SHARING_PERCENTAGE_OF_SUBDESTINATION_7_-P07-',
                    'QUEUEABLE_ALTERNATIVE_-QA-', 'CONTINUATION_TREE_-CNT-',
                    'STARTING_POINT_OF_CHARGING_ANALYSIS_-SA-',
                    'DEFAULT_CHARGING_AREA_-DCA-', 'RESTRICTION_OF_SUBDESTINATION_-SRESTR-',
                    'CALL_CATEGORY_-CAT-', 'INVOKING_OF_AUTOMATIC_RE-ROUTING_-IARR-',
                    'CALL_DURATION_RESTRICTION_-CDUR-',
                    'CHARGING_INDEX_OF_PRIMARY_ROUTING_ALTERNATIVE_RESTRICTION_-PCHI-',
                    'RESTRICTION_OF_PRIMARY_ROUTING_ALTERNATIVE_-PRESTR-',
                    'PERCENTAGE_VALUE_OF_PRIMARY_ROUTING_ALTERNATIVE_RESTRICTION_-PPERC-',
                    'NAME_OF_SUBDEST_IN_PRIMARY_ROUTING_ALTERNATIVE_RESTRICTION_-PNSDEST-',
                    'NUMBER_OF_SUBDEST_IN_PRIMARY_ROUTING_ALTERNATIVE_RESTRICTION_-PSDEST-',
                    'DESTINATION_STATE_-DSTATE-', 'CHARGING_POINT_-CP-',
                    'TIME_CONTROLLED_ROUTING_-TCR-',
                    'START_INFORMATION_OF_CONTINUATION_ANALYSIS_-SPCH-',
                    'RESTRICTION_CLASS_-SRCL-', 'LANGUAGE_IDENTIFIER_-LANGID-']

            NDEST = llaves[2]
            DEST = llaves[3]
            NAME = llaves[4]
            ALT = llaves[5]
            CORG = llaves[6]
            TMR = llaves[7]
            NCHA = llaves[8]
            NSDEST = llaves[9]
            NL = llaves[10]
            ROU = llaves[11]
            SAN = llaves[12]
            SPR = llaves[13]
            ANN = llaves[14]
            SSET = llaves[15]
            PCA = llaves[16]
            CANA = llaves[17]
            SSQT = llaves[18]
            CT = llaves[19]
            SP = llaves[20]
            SDTYPE = llaves[21]
            MNL = llaves[22]
            CHECK = llaves[23]
            CNP = llaves[24]
            PC = llaves[25]
            EC = llaves[26]
            PBX = llaves[27]
            PA = llaves[28]
            IA = llaves[29]
            ATTR = llaves[30]
            MDC = llaves[31]
            ACAS = llaves[32]
            SELO = llaves[33]
            NP = llaves[34]
            LOAD_SHARING_MODE= llaves[35]
            P00 = llaves[36]
            P01 = llaves[37]
            P02 = llaves[38]
            P03 = llaves[39]
            P04 = llaves[40]
            P05 = llaves[41]
            P06 = llaves[42]
            P07 = llaves[43]
            QA = llaves[44]
            CNT = llaves[45]
            SA = llaves[46]
            DCA = llaves[47]
            SRESTR = llaves[48]
            CAT = llaves[49]
            IARR = llaves[50]
            CDUR = llaves[51]
            PCHI = llaves[52]
            PRESTR = llaves[53]
            PPERC = llaves[54]
            PNSDEST = llaves[55]
            PSDEST = llaves[56]
            DSTATE = llaves[57]
            CP = llaves[58]
            TCR = llaves[59]
            SPCH = llaves[60]
            SRCL = llaves[61]
            LANGID = llaves[62]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RIL INTERROGATE ANALYSIS COMPONENTS
                    # ZRIL:NDEST=ADDBC113CTR1;
                    """
                        RIL: ( NDEST = <name of destination> |
                        DEST = <number of destination>... |
                        NSDEST = <name of subdestination> |
                        SDEST = <number of subdestination>... |
                        NCHA = <name of charging case> |
                        CHA = <number of charging case>... |
                        CHI = <number of charging index>... ) ,

                        [ DSTATE = <destination state> |
                        SRESTR = <restriction of subdestination> |
                        PRESTR = <restriction of primary routing alt> |
                        SRCL = <subdestination restriction class>|
                        [ OUT= <printout format> | F def] ] ]... ;
                    """
                    if str(dataframe[NDEST][index]) != "nan":
                        mml_command_activate = "ZRIL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NDEST",valor=dataframe[NDEST][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RDE CREATE ANALYSIS COMPONENT
                    # ZRDE:NDEST=ANN0754,ALT=0:NSDEST=ANN0754,SDTYPE=A:NCHA=NOCHARGE,CORG=0:;
                    """
                        RDE: ( NCHA = <name of charging> |
                        NSDEST = <name of subdestination> |
                        NDEST = <name of destination> |
                        ALT = [ <alternative> | <primary subdestination> def ] ) ... :

                        ( [ NL = <number length> ] |
                        ( NSDEST = <name of subdestination> |
                        ROU = <outgoing route> | SAN = <subscriber number analysis> |
                        SPR = <special route> | ANN = <announcement specifier> |
                        SSET = <service set> <option> |
                        PCA = <pre connection announcement index> <option> ) |

                        CANA= <chargeability of announcement to A-subscriber> <option> |
                        CT = <call type> | SP = <seizure point> |
                        [ UC = [ <use of charging> <option> | N def] |
                        SDTYPE = <subdestination type> |
                        MNL = <minimum number length> |
                        CHECK = [ <checking of associated analyses> | N def ] ] ... : |

                        CP = <charging point> |
                        [ NCHA = <name of charging case> | PT = <pulse train> |
                        CORG = <number of charging origin> |
                        CNT = <continuation tree> |
                        SA = <starting point of charging analysis> |
                        TCI = <interruption of time charging for B-on-hook time> |
                        OCCON = <counters set on outgoing circuit> |
                        ICCON = <counters set on incoming circuit> |
                        MCZ = <main charging zone> |
                        ACZ = <first additional charging zone> |


                        IAC = <incoming accounting zone> |
                        OAC = <outgoing accounting zone> |
                        DCA = <default charging area> <option> |
                        TMR = <transmission medium requirement> <option> |
                        TTY = [ <tariff type> | <tariff type not indicated> def ] <option> |
                        OAOC = [ <charging only for AOC | N def ] <option> |
                        CM = [ <charging mode> | PLS def ] <option> |
                        ANC = [ <accept no charge> | CHA def ] <option> |
                        ACNC = [ <free call information to incircuit> |
                        ACAN (ACM and ANU) def ] <option> |
                        NCB = [ <no charge B answered> | CHA def ] <option> |
                        NCAM = <name of charging modification> <option> ] ... ) ... ;
                    """
                    if str(dataframe[NDEST][index]) != "nan":
                        mml_command = "ZRDE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALT",valor=dataframe[ALT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NL",valor=dataframe[NL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ROU",valor=dataframe[ROU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAN",valor=dataframe[SAN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANN",valor=dataframe[ANN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET",valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCA",valor=dataframe[PCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CANA",valor=dataframe[CANA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CT",valor=dataframe[CT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SP",valor=dataframe[SP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SDTYPE",valor=dataframe[SDTYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNL",valor=dataframe[MNL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHECK",valor=dataframe[CHECK][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CP",valor=dataframe[CP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CORG",valor=dataframe[CORG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CNT",valor=dataframe[CNT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SA",valor=dataframe[SA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DCA",valor=dataframe[DCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMR",valor=dataframe[TMR][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # RMM MODIFY GENERAL DATA OF DESTINATION
                    # ZRMM:NDEST=ANN0754:PA=N,SELO=A-P-D;
                    """
                        RMM: (NDEST = <destination name> |
                        DEST = <destination number>):

                        [NAME = <new destination name> |
                        NL = <number length> |
                        CNP = <change in numbering planning> |
                        PC = <priority class> |
                        EC = <emergency call> |
                        PBX = <branch exchange service> |
                        PA = <activation of preconnection announcement request> <optional> |
                        IA = <prevention of intermediate announcement> <optional> |
                        SSET = <service set> <optional> |
                        ATTR = <attribute index> <optional> |


                        MDC = <minimum digit count> <optional> |
                        ACAS = <activation of charging area sending> <optional> |
                        NP = <number portability service> <optional> |
                        SELO = <selection order of alternative> |
                        IARR = <invoking of automatic re-routing> <optional> |
                        CDUR = <call duration restriction> <optional> |
                        MINNL = <minimum number length restriction> <optional> |
                        MAXNL = <maximum number length restriction> <optional> |
                        INSTR = <maximum number length instruction> <optional> |
                        DSTATE = <destination state> |
                        PRESTR = <restriction of primary routing  alternative>|

                        PPERC = <percentage value of primary routing   alternative restriction> |
                        (PNSDEST = <name of subdest in primary routing   alternative restriction> |
                        PSDEST = <number of subdest in primary routing  alternative restriction>) |
                        PCHI = <charging index of primary routing
                        alternative restriction> |]...,[CHECK = [<checking of  associated analyses> | N def]]:

                        [P00 = <subdestination type and percentage value of subdestination 0>       ...|
                        P04 = <subdestination type and percentage value of subdestination        4>... |
                        P19 = <subdestination type and percentage value of subdestination 19>                 <optional>]...;
                    """
                    if str(dataframe[NDEST][index]) != "nan":
                        mml_command = "ZRMM:"
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEST",valor=dataframe[DEST][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NL",valor=dataframe[NL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CNP",valor=dataframe[CNP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PC",valor=dataframe[PC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EC",valor=dataframe[EC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PBX",valor=dataframe[PBX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PA",valor=dataframe[PA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IA",valor=dataframe[IA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET",valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATTR",valor=dataframe[ATTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MDC",valor=dataframe[MDC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACAS",valor=dataframe[ACAS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP",valor=dataframe[NP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SELO",valor=dataframe[SELO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IARR",valor=dataframe[IARR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDUR",valor=dataframe[CDUR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DSTATE",valor=dataframe[DSTATE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRESTR",valor=dataframe[PRESTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PPERC",valor=dataframe[PPERC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PNSDEST",valor=dataframe[PNSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PSDEST",valor=dataframe[PSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCHI",valor=dataframe[PCHI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHECK",valor=dataframe[CHECK][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P00",valor=dataframe[P00][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P01",valor=dataframe[P01][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P02",valor=dataframe[P02][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P03",valor=dataframe[P03][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P04",valor=dataframe[P04][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P05",valor=dataframe[P05][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P06",valor=dataframe[P06][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="P07",valor=dataframe[P07][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # RMJ MODIFY ALTERNATIVE DATA OF DESTINATION
                    # ZRMJ:
                    """
                        RMJ: (NDEST = <destination name> |
                        DEST = <destination number>),
                        [ALT = [<alternative> | <all> def] |
                        CORG = [<charging origin> | 0 def] |
                        TMR = <transmission medium requirement> <optional>]...:

                        (QA = <queueable alternative> |
                        (NSDEST = <new subdestination name> |
                        SDEST = <new subdestination number>) |
                        (CNT = <continuation tree>,
                        (SA = <starting point of charging analysis> |
                        DCA = <default charging area> <optional>) |
                        NCHA = <new charging name>) |
                        SRESTR = <restriction of subdestination> |
                        ATTR = <attribute index> <optional>
                        CAT = <call category> <optional>)...,
                    """
                    if str(dataframe[NDEST][index]) != "nan":
                        mml_command = "ZRMJ:"
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEST",valor=dataframe[DEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALT",valor=dataframe[ALT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CORG",valor=dataframe[CORG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMR",valor=dataframe[TMR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="QA",valor=dataframe[QA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CNT",valor=dataframe[CNT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SA",valor=dataframe[SA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DCA",valor=dataframe[DCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SRESTR",valor=dataframe[SRESTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATTR",valor=dataframe[ATTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CAT",valor=dataframe[CAT][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'outgoing_call_barring_analysis':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                        RK - Outgoing Call Barring Analysis Handling
            # RKI INTERROGATE OUTGOING CALL BARRING ANALYSIS  :   ZRKI:ODB=BOIC,TON=SUB,ATYPE=N,DIG=C999;            #
            # RKC CREATE OUTGOING CALL BARRING ANALYSIS       :   ZRKC:ODB=BOIC,SS=,TON=SUB,ATYPE=N,DIG=C999,:TONE=0,NOTIF=N,;
            #                                                 :   ZRKC:SS=BOIC,TON=INT,ATYPE=N,:TONE=0,NOTIF=N,;            #
            # RKM MODIFY OUTGOING CALL BARRING ANALYSIS       :   ZRKM:ODB=BOIC,TON=SUB,ATYPE=N,DIG=C999,:ANN=995,;
            #                                                 :   ZRKM:SS=BOIC,TON=INT,ATYPE=N,DIG=,:ANN=995,;
            #################################################################################

            print(colored("Documento MML Commands a usar: DN986791","green"))

            llaves = ['Unnamed: 0', 'ACTION $',
                    'ELEMENT_TO_BE_ANALYSED_-_OPERATOR_DETERMINED_BARRING_CATEGORY_-ODB-',
                    'ELEMENT_TO_BE_ANALYSED_-_SUPPLEMENTARY_SERVICE_CATEGORY_-SS-',
                    'ANALYSIS_TREE_-TREE-', 'TYPE_OF_NUMBER_-TON-', 'ANALYSIS_TYPE_-ATYPE-',
                    'DIGITS_TO_ANALYZE_-DIG-', 'TYPE_OF_TONE_-TONE-',
                    'ANNOUNCEMENT_INDEX_-ANN-', 'NOTIFICATION_-NOTIF-',
                    'SPECIAL_ROUTE_NUMBER_-SPR-']

            ODB = llaves[2]
            SS = llaves[3]
            TREE = llaves[4]
            TON = llaves[5]
            ATYPE = llaves[6]
            DIG = llaves[7]
            TONE = llaves[8]
            ANN = llaves[9]
            NOTIF = llaves[10]
            SPR = llaves[11]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRKI:ODB=BOIC,TON=SUB,ATYPE=N,DIG=C999;
                    # ZRKI:SS=BOIC,TON=SUB,ATYPE=N,DIG=C999;
                    """
                        RKI: [ TREE = [ <analysis tree> <optional> | 65 def ] ],
                        ( ODB = <operator determined barring category> <optional> |
                        SS = <supplementary service category> ),
                        [ TON = <type of number> |
                        ATYPE = [ <analysis type> | N def ] |
                        DIG = <digits to analyse>... ]... ;
                    """
                    if str(dataframe[ODB][index]) != 'nan' or str(dataframe[SS][index]) != 'nan' :
                        mml_command_activate = "ZRKI:"
                        if str(dataframe[ODB][index]) != 'nan':
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ODB",valor=dataframe[ODB][index],separador=",", comillas="")
                        if str(dataframe[SS][index]) != 'nan':
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SS",valor=dataframe[SS][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ATYPE",valor=dataframe[ATYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="DIG",valor=dataframe[DIG][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRKC:ODB=BOIC,TON=SUB,ATYPE=N,DIG=C999,:TONE=0,NOTIF=N,;
                    # ZRKC:SS=BOIC,TON=INT,ATYPE=N,:TONE=0,NOTIF=N,;
                    """
                        RKC: [ TREE = [ <analysis tree> <optional> | 65 def ] ],
                        ( ODB = <operator determined barring category> <optional> |
                        SS = <supplementary service category> ),
                        TON = <type of number>,
                        [ ATYPE = [ <analysis type> | N def ] |
                        DIG = <digits to analyse>... ]...:
                        ( ( TONE = <type of tone> |
                        ANN = <announcement specifier> |
                        NOTIF = <notification> )... |
                        SPR = <special route number> );
                    """
                    if str(dataframe[ODB][index]) != 'nan' or str(dataframe[SS][index]) != 'nan' :
                        mml_command = "ZRKC:"
                        if str(dataframe[ODB][index]) != 'nan':
                            mml_command = Core.formar_mml(mml_command, parametro="ODB",valor=dataframe[ODB][index],separador=",", comillas="")
                        if str(dataframe[SS][index]) != 'nan':
                            mml_command = Core.formar_mml(mml_command, parametro="SS",valor=dataframe[SS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATYPE",valor=dataframe[ATYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIG",valor=dataframe[DIG][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TONE",valor=dataframe[TONE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANN",valor=dataframe[ANN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOTIF",valor=dataframe[NOTIF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'routes':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RR - Route Handling
            # RRI INTERROGATE ROUTE  :   ZRRI:GSW:ROU=2100:;
            # RRC CREATE ROUTE       :   ZRRC:EXT:ROU=2100,OUTR=OBIC0,NCCP=OLCM,STP=1,TON=NET,NCGR=IPV23PRA:;
            # RRM MODIFY ROUTE       :   ZRRM:ROU=2100,NCLISET=OLCM,UPDR=2625,CGM=N:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986846","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'ROUTE_NUMBER_-ROU-',   'ROUTE_TYPE_-_DIRECTION_-TYPE-', 'SWITCH_TYPE',
                      'SUBSCRIBER_SWITCH_NUMBER', 'ORDINAL_NUMBER_-ORD-', 'TRANSMISSION_MEDIUM_TYPE_-TMT-', 'CALL_CONTROL_PARAMETER_SET_NAME_-NCCP-',
                      'OUTGOING_REGISTER_SIGNALING_-OUTR-', 'STARTING_POINT_FOR_OUTGOING_DIALLING_-STP-',  'CIRCUIT_GROUP_NAME_-NCGR-', 'TYPE_OF_NUMBER_-TON-',
                      'SATELLITE_CONNECTION_-SAT-', 'AUTOMATIC_TRANSMISSTION_AND_SIGNALLING_EQUIPMENT_-ATME-', 'DIGITAL_CIRCUIT_MULTIPLICATION_EQUIPMENT_-DCME-',
                      'ECHO_CANCELLOR_-ECHO-', 'CONTINUITY_CHECK-OPTION-_-CONT-', 'CIRCUIT_GROUP_SELECTION_METHOD_-CGM-',
                      'CLI_RESTRICTION-OPTION-_-CLIR-', 'SEQUENCE_HUNTING_ON_ROUTE_-SEQH-',
                      'CALLING_PARTY_IDENTITY_SENDING_RESTRICTION_IN_INITIAL_ADDRESS_MESSAGE_-ICR-',
                      'CALLING_PARTY_IDENTITY_SENDING_RESTRICTION_IN_REQUEST_-RCR-', 'CALLING_PARTY_IDENTITY_SENDING_RESTRICTION_IN_REQUEST_FOR_TRACING_-MCR-',
                      'ORIGINAL_CALLED_PARTY_IDENTITY_SENDING_RESTRICTION_-OCR-',  'REDIRECTING_PARTY_IDENTITY_SENDING_RESTRICTION_-RPR-',
                      'ROUTE_FACILITIES_-FCL-',  'ADDRESS_PRESENTATION_RESTRICTION_INFO_TRANSFER_NOT_SUPPORTED_-OPTION-_-APRI-',
                      'ASYMMETRIC_THROUGH_CONNECTION_-OPTION-_-ASTC-', 'CLI_FORMATTING_SET_NAME_-NCLISET-', 'CLI_FORMATTING_SET_NUMBER_-CLISET-',
                      'ADDITIONAL_CALLING_PARTY_SENDING_RESTRICTION_-OPTION-_-AICR-', 'PRESENTATION_NUMBER_SENDING_RESTRICTION_-OPTION-_-PNR-',
                      'REDIRECTING_NUMBER_PRESENTATION_RESTRICTION_-OPTION-_-RNPR-', 'PARTIAL_CLI_ALLOWED_-PCLI-', 'NETWORK_ELEMENT_FUNTIONALITY_-NEF-',
                      'USER_PLANE_DESTINATION_REFERENCE_-UPDR-', 'LOCAL_BEARER_CONTROL_UNIT_IDENTIFIER_-LBCUID-',  'WIDEBAND_AMR_CODEC_-OPTION-_-WBAMR-',
                      'ADDITIONAL_CIRCUIT_GROUP_SELECTION_-ACGM-']


            ROU = llaves[2]
            TYPE = llaves[3]
            SWITCH_TYPE= llaves[4]
            SUBSCRIBER_SWITCH_NUMBER= llaves[5]
            ORD = llaves[6]
            TMT = llaves[7]
            NCCP = llaves[8]
            OUTR = llaves[9]
            STP = llaves[10]
            NCGR = llaves[11]
            TON = llaves[12]
            SAT = llaves[13]
            ATME = llaves[14]
            DCME = llaves[15]
            ECHO = llaves[16]
            CONT = llaves[17]
            CGM = llaves[18]
            CLIR = llaves[19]
            SEQH = llaves[20]
            ICR = llaves[21]
            RCR = llaves[22]
            MCR = llaves[23]
            OCR = llaves[24]
            RPR = llaves[25]
            FCL = llaves[26]
            APRI = llaves[27]
            ASTC = llaves[28]
            NCLISET = llaves[29]
            CLISET = llaves[30]
            AICR = llaves[31]
            PNR = llaves[32]
            RNPR = llaves[33]
            PCLI = llaves[34]
            NEF = llaves[35]
            UPDR = llaves[36]
            LBCUID = llaves[37]
            WBAMR = llaves[38]
            ACGM = llaves[39]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRRI:GSW:ROU=2100:;
                    """
                        RRI: (GSW | SSW <subscriber stage number>):
                        [ROU = <route number> ... |
                        NCGR = <circuit group name> ... |
                        <all routes> def ];
                    """
                    if str(dataframe[ROU][index]) != "nan" :
                        mml_command_activate = "ZRRI:GSW:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ROU",valor=dataframe[ROU][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NCGR",valor=dataframe[NCGR][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # SOLO RUTAS EXTERNAS
                    # ZRRC:EXT:ROU=2100,OUTR=OBIC0,NCCP=OLCM,STP=1,TON=NET,NCGR=IPV23PRA:;
                    """
                        RRC: EXT:
                        ROU = <external route number>,
                        OUTR = outgoing register signalling>,
                        STP = <starting point for outgoing dialling>,
                        NCGR = <circuit group name>...,
                        NCCP = <name of the call control parameter set>,
                        [ TON = <type of number>] ... ;
                    """
                    if str( dataframe[TYPE][index] ) == "EXT" :
                        mml_command = "ZRRC:EXT:"
                        mml_command = Core.formar_mml(mml_command, parametro="ROU",valor=dataframe[ROU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OUTR",valor=dataframe[OUTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STP",valor=dataframe[STP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCGR",valor=dataframe[NCGR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCCP",valor=dataframe[NCCP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    #  ZRRM:ROU=2100,NCLISET=OLCM,UPDR=2625,CGM=N:;
                    """
                        RRM: ROU = <external route number>,
                        [ STP = <starting point for outgoing dialling> |
                        OUTR = <outgoing register signalling> |
                        TMT = <transmission medium type> |
                        SAT = <satellite connection> |
                        ATME = <automatic transmission measuring and signalling testing equipment> |
                        DCME = <digital circuit multiplication equipment> |
                        ECHO = <echo cancelling> |
                        CONT = <continuity check> <option> |
                        TON = <type of number> |
                        CGM = <circuit group selection method> |
                        CLIR = <calling line identification restriction> <option> |
                        ICR = <calling party identity sending restriction in initial address
                        message> |
                        RCR = <calling party identity sending restriction in request> |
                        MCR = <calling party identity sending restriction in request for tracing> |
                        OCR = <original called party identity sending restriction> |
                        RPR = <redirecting party identity sending restriction> |
                        FCL = <route facilities> <option> |
                        APRI = <address presentation restricted information transfer not supported>
                        <option> |
                        ASTC = <asymmetric through connection> <option> |
                        NCCP = <name of the call control parameter set> |
                        NCLISET = <existing cli formatting set name> |
                        CLISET = <existing cli formatting set number> |
                        PCLI = <allows sending of partial CLI> <option> |
                        NEF = <network element function> <option> |
                        UPDR = <user plane destination reference id> |
                        LBCUID = <local bearer control unit identifier>|
                        WBAMR = <wideband-amr codec> <option> |
                        ACGM = <additional circuit group selection method>];
                    """
                    if str( dataframe[ROU][index] ) != "nan" :
                        mml_command = "ZRRM:"
                        mml_command = Core.formar_mml(mml_command, parametro="ROU",valor=dataframe[ROU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMT",valor=dataframe[TMT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAT",valor=dataframe[SAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATME",valor=dataframe[ATME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DCME",valor=dataframe[DCME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ECHO",valor=dataframe[ECHO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CONT",valor=dataframe[CONT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGM",valor=dataframe[CGM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLIR",valor=dataframe[CLIR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ICR",valor=dataframe[ICR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RCR",valor=dataframe[RCR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCR",valor=dataframe[MCR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OCR",valor=dataframe[OCR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RPR",valor=dataframe[RPR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FCL",valor=dataframe[FCL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="APRI",valor=dataframe[APRI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASTC",valor=dataframe[ASTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCLISET",valor=dataframe[NCLISET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLISET",valor=dataframe[CLISET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCLI",valor=dataframe[PCLI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NEF",valor=dataframe[NEF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPDR",valor=dataframe[UPDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LBCUID",valor=dataframe[LBCUID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="WBAMR",valor=dataframe[WBAMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACGM",valor=dataframe[ACGM][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'routing_attribute_final_result':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RQ - Attribute Analysis Handling
            # RQQ INTERROGATE FINAL RESULT(S)   :   ZRQQ:ROU,ANNCART:;
            # RQL CREATE ROUTING RESULT         :   ZRQL:ANNCART,CONT:TREE=501,ANNUM=100,ANCHA=NOCHG,SSET=0,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN0976468","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_ROUTING_RESULT !', 'MAIN_RESULT',
                      'DIGIT_ANALYSIS_TREE_-TREE-', 'ANNOUNCEMENT_NUMBER_-ANNUM-',
                      'CHARGING_INFORMATION_-ANCHA-', 'SERVICE_SET_INDEX_-SSET-',
                      'CAUSE_CODE__-CAUSE-', 'ORIGINAL_DIALLING_CLASS_-ODC-',
                            'FINAL_RESULT_DATA_-_TREE_FOR_OUTGOIN_CALL_BARRING_ANALYSIS-OCBTREE-',
                            'ORIG_PARAMETER_TO_ROUTE_HEADER_-ORIGPROU-']

            ROUTING_RESULT= llaves[2]
            MAIN_RESULT= llaves[3]
            TREE = llaves[4]
            ANNUM = llaves[5]
            ANCHA = llaves[6]
            SSET = llaves[7]
            CAUSE = llaves[8]
            ODC = llaves[9]
            OCBTREE = llaves[10]
            ORIGPROU = llaves[11]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRQQ:ROU,ANNCART:;
                    """
                        RQQ: ( AIF | CHA | EOS | ROU | IN | SERV ) ,
                        [ <name of final result> | <all> def ] ;
                    """
                    if str(dataframe[ROUTING_RESULT][index]) != "nan" :
                        mml_command_activate = "ZRQQ:ROU,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[ROUTING_RESULT][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRQL:ANNCART,CONT:TREE=501,ANNUM=100,ANCHA=NOCHG,SSET=0,:;
                    """
                        RQL: <name of routing result> ,
                        CONT :
                        [ TREE = <digit analysis tree> | # def ] ,
                        [ ANNUM = <announcement number> | # def ] ,
                        [ ANCHA = <routing information> | # def ] ,
                        [ SSET = <service set index> | 0 def ] ,
                        [ ODC = <original dialling class> ] ,
                        [ ORIGPROU = <orig parameter to route header> ];
                        STOP :
                        [ ANNUM = <announcement number> | # def ] ,
                        [ ANCHA = <routing information> | # def ],
                        [ CAUSE = <cause code> | # def];
                    """
                    if str( dataframe[MAIN_RESULT][index] ) == "CONT" :
                        mml_command = "ZRQL:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ROUTING_RESULT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MAIN_RESULT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANNUM",valor=dataframe[ANNUM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANCHA",valor=dataframe[ANCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET",valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ORIGPROU",valor=dataframe[ORIGPROU][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    if str( dataframe[MAIN_RESULT][index] ) == "STOP" :
                        mml_command = "ZRQL:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ROUTING_RESULT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MAIN_RESULT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANNUM",valor=dataframe[ANNUM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANCHA",valor=dataframe[ANCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CAUSE",valor=dataframe[CAUSE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'special_routes__gsm_end_':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RP - Special Route Handling
            # RPI INTERROGATE SPECIAL ROUTE          :   ZRPI:SPR=1;
            # RPE CREATE SPECIAL ROUTE FOR GSM END   :   ZRPE:SPR=1,STP=1,OUTR=OMCG0;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986822","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SPECIAL_ROUTE_FILE_RECORD_NUMBER_-SPR-', 'SENDING_OF_NUMBERS_START_POINT_-STP- !', 'SIGNALLING_NAME_-OUTR- !']

            SPR = llaves[2]
            STP = llaves[3]
            OUTR = llaves[4]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRPI:SPR=1;
                    """
                        RPI: ( SRT = <special route type> |
                        SPR = <special route record number>);
                    """
                    if str(dataframe[SPR][index]) != "nan" :
                        mml_command_activate = "ZRPI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SPR",valor=dataframe[SPR][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRPE:SPR=1,STP=1,OUTR=OMCG0;
                    """
                        RPE: OUTR = <signalling name>,
                        STP = <sending of numbers start point>,
                        [SPR = <special route record number> |
                        <first free record> def];
                    """
                    if str( dataframe[SPR][index] ) != "nan" :
                        mml_command = "ZRPE:"
                        mml_command = Core.formar_mml(mml_command, parametro="OUTR",valor=dataframe[OUTR][index],separador=";", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STP",valor=dataframe[STP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'special_routes__hlr_enquiry_':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RP - Special Route Handling
            # RPI INTERROGATE SPECIAL ROUTE              :   ZRPI:SPR=1;
            # RPR CREATE SPECIAL ROUTE FOR HLR ENQUIRY   :   ZRPR:SPR=2,STP=1,NI=NA0,TREE=0,CORG=0,SSSET=OFF,STCSI=OFF,::;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986822","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SPECIAL_ROUTE_NUMBER_-SPR-', 'SENDING_OF_NUMBERS_START_POINT_-STP- !', 'NETWORK_INDICATOR_-NI-',
                      'SIGNALLING_POINT_CODE_-SPC-', 'MSRN_ANALYSIS_TREE_-TREE-', 'CHARGING_ORIGIN_-CORG-', 'DIGITS_-DIG-', 'TYPE_OF_NUMBER_-TON-',
                      'NUMBERING_PLAN_-NP-', 'TRANSLATION_TYPE_-TT-', 'CALLING_PARTY_INFORMATION_-CLI-', 'OPTIMAL_ROUTING_INTERROGATION_INDICATOR_-ORII-',
                      'SUPPRESS_T-CSI_INDICATOR_-STCSI-',   'SUPPRESS_SERVICE_SET_INDICATOR_-SSSET-']

            SPR = llaves[2]
            STP = llaves[3]
            NI = llaves[4]
            SPC = llaves[5]
            TREE = llaves[6]
            CORG = llaves[7]
            DIG = llaves[8]
            TON = llaves[9]
            NP = llaves[10]
            TT = llaves[11]
            CLI = llaves[12]
            ORII = llaves[13]
            STCSI = llaves[14]
            SSSET = llaves[15]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRPI:SPR=1;
                    """
                        RPI: ( SRT = <special route type> |
                        SPR = <special route record number>);
                    """
                    if str(dataframe[SPR][index]) != "nan" :
                        mml_command_activate = "ZRPI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SPR",valor=dataframe[SPR][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRPR:SPR=2,STP=1,NI=NA0,TREE=0,CORG=0,SSSET=OFF,STCSI=OFF,::;
                    """
                        RPR: [STP = <sending of numbers start point>],
                        [NI = <network> | <NA0> def],
                        [SPC = <signalling point code> | <0> def ],
                        [DIG = <digits>] ,
                        [TON = <type of number>| <INT> def ],
                        [NP = <numbering plan> | <E164> def ],
                        [TREE = <MSRN analysis tree> | <0> def <option>],
                        [CORG = <charging origin> | <0> def <option>],
                        [SPR = <special route record number> | <free> def],
                        [TT = <translation type> | <255> def <option>],
                        [ORII = <optimal routing interrogation indicator> | OFF def <option>],
                        [STCSI = <suppress TCSI indicator> | OFF def <option>],
                        [SSSET = <suppress service set indicator> | OFF def <option>],
                        [STPAP = <starting point applying instruction> | BOTH def, <option>],
                        [IMPREG = <implicit registration> | N def, <option>]:
                        [<CLI> | OFF def] <optional parameter block>;
                    """
                    if str( dataframe[SPR][index] ) != "nan" :
                        mml_command = "ZRPR:"
                        mml_command = Core.formar_mml(mml_command, parametro="STP",valor=dataframe[STP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NI",valor=dataframe[NI][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPC",valor=dataframe[SPC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIG",valor=dataframe[DIG][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP",valor=dataframe[NP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[TREE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CORG",valor=dataframe[CORG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TT",valor=dataframe[TT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ORII",valor=dataframe[ORII][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STCSI",valor=dataframe[STCSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSSET",valor=dataframe[SSSET][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'special_routes__inter_msc_ho_':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RP - Special Route Handling
            # RPI INTERROGATE SPECIAL ROUTE                     :   ZRPI:SPR=1;
            # RPH CREATE SPECIAL ROUTE FOR INTER MSC HANDOVER   :   ZRPH:SPR=50,STP=1,OUTR=OMCG0,;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986822","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SPECIAL_ROUTE_NUMBER_-SPR-',
                      'SENDING_OF_NUMBERS_START_POINT_-STP- !', 'OUTGOING_REGISTER_SIGNALLING_-OUTR- !', ]

            SPR = llaves[2]
            STP = llaves[3]
            OUTR = llaves[4]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRPI:SPR=1;
                    """
                        RPI: ( SRT = <special route type> |
                        SPR = <special route record number>);
                    """
                    if str(dataframe[SPR][index]) != "nan" :
                        mml_command_activate = "ZRPI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SPR",valor=dataframe[SPR][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRPH:SPR=50,STP=1,OUTR=OMCG0,;
                    """
                        RPH: OUTR = <signalling name>,
                        STP = <sending of numbers start point>,
                        [SPR = <special route record number> |
                        <first free record> def];
                    """
                    if str( dataframe[SPR][index] ) != "nan" :
                        mml_command = "ZRPH:"
                        mml_command = Core.formar_mml(mml_command, parametro="OUTR",valor=dataframe[OUTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STP",valor=dataframe[STP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'special_routes__number_modif_':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RN - Number Modification
            # RNI INTERROGATE NUMBER MODIFICATION  :   ZRNI:SPR=1100;
            # RNC CREATE NUMBER MODIFICATION       :   ZRNC:SPR=1000:SRD=5,NRD=2,TON=NAT,DST=IGN,:TREE=SAME,;
            #                                          ZRNC:SPR=1100:SAD=1,DIG=033212980003,TON=NAT,DST=IGN,:ROU=2611;
            # RNM MODIFY NUMBER MODIFICATION       :   ZRNM:SPR=1100:SRD=1,NRD=4;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986819","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SPECIAL_ROUTE_NUMBER_-SPR- !', 'START_POINT_OF_REMOVED_DIGITS_-SRD-',
                      'START_POINT_OF_ADDED_DIGITS_-SAD-', 'NUMBER_OF_THE_DIGITS_TO_BE_REMOVED_-NRD-', 'DIGITS_TO_BE_ADDED_-DIG-',
                      'TYPE_OF_NUMBER_-TON-', 'DIGITS_FOR_STATISTICS_-DST-', 'DIGITS_FOR_CCBS_REGISTRATION_-DCCBR-',
                      'ROUTE_-_TREE_TO_CONTINUE_ANALYZING', 'ROUTE_-_TREE_NO._TO_CONTINUE_ANALYZING', 'DEFAULT_ANALYSIS_TREE_-DTREE-',
                      'LATER_USE_OF_REMOVED_DIGITS_-RDU-', 'CIRCUIT_CODE_OF_TNS_-CCTNS-', 'CIRCUIT_IDENTIFICATION_CODE_OF_TNS_-CICT-',
                      'CIRCUIT_IDENTIFICATION_CODE_OF_CIP_-CICC-',  'CIRCUIT_CODE_OF_MF_-CCMF-', 'CONPRT']

            SPR = llaves[2]
            SRD = llaves[3]
            SAD = llaves[4]
            NRD = llaves[5]
            DIG = llaves[6]
            TON = llaves[7]
            DST = llaves[8]
            DCCBR = llaves[9]
            ROU = llaves[10]      # ROUTE_-_TREE_TO_CONTINUE_ANALYZING  [ROU]
            ROU_NUM = llaves[11]  # ROUTE_-_TREE_NO._TO_CONTINUE_ANALYZING  [2611]
            DTREE = llaves[12]
            RDU = llaves[13]
            CCTNS = llaves[14]
            CICT = llaves[15]
            CICC = llaves[16]
            CCMF = llaves[17]
            CONPRT= llaves[18]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRNI:SPR=1100;
                    """
                        RNI: [ SPR = < special route number > ... |
                        < all > def ] ;
                    """
                    if str(dataframe[SPR][index]) != "nan" :
                        mml_command_activate = "ZRNI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SPR",valor=dataframe[SPR][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRNC:SPR=1000:SRD=5,NRD=2,TON=NAT,DST=IGN,:TREE=SAME,;
                    """
                        RNC: SPR = < special route number > :
                        ( SRD = < start point of removed digits > |
                        SAD = < start point of added digits > |
                        NRD = < number of the digits to be removed > |
                        DIG = < digits to be added > |
                        DST = ( ORG / MOD / IGN |IGN def ) |
                        RDU = ( Y / N | N def ) < optional > |
                        TON = ( < type of number > | SUB def )
                        CCTNS = < circuit code of TNS > < optional > |
                        CCMF = ( < circuit code for MF > | NONE def ) | < optional > |
                        CICC = < carrier identification code of CIP > < optional> |
                        CICT = < carrier identification code of TNS > < optional> ) ... :
                        ( ROU = < external route > |
                        TREE = < analysis tree > |
                        DTREE = ( < default analysis tree > | NONE def ) < optional > ) ;
                    """
                    if str( dataframe[SPR][index] ) != "nan" :
                        mml_command = "ZRPR:"
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SRD",valor=dataframe[SRD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAD",valor=dataframe[SAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NRD",valor=dataframe[NRD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIG",valor=dataframe[DIG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DST",valor=dataframe[DST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RDU",valor=dataframe[RDU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CCTNS",valor=dataframe[CCTNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CCMF",valor=dataframe[CCMF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CICC",valor=dataframe[CICC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CICT",valor=dataframe[CICT][index],separador=":", comillas="")
                        if str(dataframe[ROU][index]) == 'ROU':
                            mml_command = Core.formar_mml(mml_command, parametro="ROU",valor=dataframe[ROU_NUM][index],separador=",", comillas="")
                        if str(dataframe[ROU][index]) == 'TREE':
                            mml_command = Core.formar_mml(mml_command, parametro="TREE",valor=dataframe[ROU_NUM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DTREE",valor=dataframe[DTREE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'subdestinations':
            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RI - Digit Analysis Interrogation
            #             RD - Digit Analysis Handling
            #             RM - Digit Analysis Modification
            # RIL INTERROGATE ANALYSIS COMPONENTS :   ZRIL:NSDEST=ANNDILO,;
            # RDE CREATE ANALYSIS COMPONENT       :   ZRDE:NSDEST=ANNDILO:SPR=128,CT=NC,SP=1:;
            # RMK MODIFY SUBDESTINATION DATA      :   ZRMK:NSDEST=ANNDILO:RC=APR;
            ##################################################################################################

            print(colored("Documento MML Commands a usar RI - Digit Analysis Interrogation: DN986788","green"))
            print(colored("Documento MML Commands a usar RD - Digit Analysis Handling: DN986764","green"))
            print(colored("Documento MML Commands a usar RM - Digit Analysis Modification: DN986807","green"))

            llaves = ['Unnamed: 0', 'ACTION $',
                      'NAME_OF_SUBDESTINATION_-NSDEST-',
                      'SUBDESTINATION_NUMBER_-SDEST-',
                      'NEW_SUBDESTINATION_NAME_-NAME-',
                      'ROUTE_-_SPEC.ROUTE_-_ANNOUNCEMENT_-_SUBSCRIBER_ANALYSIS_TYPE',
                      'ROUTE_-_SPEC.ROUTE_-_ANNOUNCEMENT_-_SUBSCRIBER_ANALYSIS_NUMBER',
                      'SEIZURE_POINT_-SP-',
                      'CALL_TYPE_-CT-',
                      'PCA_INDEX_-PCA-',
                      'SERVICE_SET_-SSET-',
                      'RELEASING_CASE_-RC-',
                      'RESTRICTION_CLASS_-SRCL-',
                      'PCA_CHARGEABLE_-CANA-',
                      'MINIMUM_NUMBER_LENGTH_-MNL-',
                      'LANGUAGE_IDENTIFIER_-LANGID-',
                      'SUBDESTINATION_TYPE_-SDTYPE-',
                      'SIGNALLING_SEQUENCE_TYPE_-SSQT-',
                      'ASSOCIATED_ANALYSES_-CHECK-']

            NSDEST = llaves[2]
            SDEST = llaves[3]
            NAME = llaves[4]
            SUBSCRIBER_ANALYSIS_TYPE = llaves[5]
            SUBSCRIBER_ANALYSIS_NUMBER = llaves[6]
            SP = llaves[7]
            CT = llaves[8]
            PCA = llaves[9]
            SSET = llaves[10]
            RC = llaves[11]
            SRCL = llaves[12]
            CANA = llaves[13]
            MNL = llaves[14]
            LANGID = llaves[15]
            SDTYPE = llaves[16]
            SSQT = llaves[17]
            CHECK = llaves[18]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RIL INTERROGATE ANALYSIS COMPONENTS
                    # ZRIL:NSDEST=ANN0100,;
                    """
                        RIL: ( NDEST = <name of destination> |
                        DEST = <number of destination>... |
                        NSDEST = <name of subdestination> |
                        SDEST = <number of subdestination>... |
                        NCHA = <name of charging case> |
                        CHA = <number of charging case>... |
                        CHI = <number of charging index>... ) ,

                        [ DSTATE = <destination state> |
                        SRESTR = <restriction of subdestination> |
                        PRESTR = <restriction of primary routing alt> |
                        SRCL = <subdestination restriction class>|
                        [ OUT= <printout format> | F def] ] ]... ;
                    """
                    if str(dataframe[NSDEST][index]) != "nan":
                        mml_command_activate = "ZRIL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RDE CREATE ANALYSIS COMPONENT
                    # ZRDE:NDEST=ANN0754,ALT=0:NSDEST=ANN0754,SDTYPE=A:NCHA=NOCHARGE,CORG=0:;
                    """
                        RDE: ( NCHA = <name of charging> |
                        NSDEST = <name of subdestination> |
                        NDEST = <name of destination> |
                        ALT = [ <alternative> | <primary subdestination> def ] ) ... :

                        ( [ NL = <number length> ] |
                        ( NSDEST = <name of subdestination> |
                        ROU = <outgoing route> | SAN = <subscriber number analysis> |
                        SPR = <special route> | ANN = <announcement specifier> |
                        SSET = <service set> <option> |
                        PCA = <pre connection announcement index> <option> ) |

                        CANA= <chargeability of announcement to A-subscriber> <option> |
                        CT = <call type> | SP = <seizure point> |
                        [ UC = [ <use of charging> <option> | N def] |
                        SDTYPE = <subdestination type> |
                        MNL = <minimum number length> |
                        CHECK = [ <checking of associated analyses> | N def ] ] ... : |

                        CP = <charging point> |
                        [ NCHA = <name of charging case> | PT = <pulse train> |
                        CORG = <number of charging origin> |
                        CNT = <continuation tree> |
                        SA = <starting point of charging analysis> |
                        TCI = <interruption of time charging for B-on-hook time> |
                        OCCON = <counters set on outgoing circuit> |
                        ICCON = <counters set on incoming circuit> |
                        MCZ = <main charging zone> |
                        ACZ = <first additional charging zone> |


                        IAC = <incoming accounting zone> |
                        OAC = <outgoing accounting zone> |
                        DCA = <default charging area> <option> |
                        TMR = <transmission medium requirement> <option> |
                        TTY = [ <tariff type> | <tariff type not indicated> def ] <option> |
                        OAOC = [ <charging only for AOC | N def ] <option> |
                        CM = [ <charging mode> | PLS def ] <option> |
                        ANC = [ <accept no charge> | CHA def ] <option> |
                        ACNC = [ <free call information to incircuit> |
                        ACAN (ACM and ANU) def ] <option> |
                        NCB = [ <no charge B answered> | CHA def ] <option> |
                        NCAM = <name of charging modification> <option> ] ... ) ... ;
                    """
                    if str(dataframe[NSDEST][index]) != "nan":
                        mml_command = "ZRDE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=":", comillas="")
                        if str(dataframe[SUBSCRIBER_ANALYSIS_TYPE][index]) != 'nan':
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSCRIBER_ANALYSIS_TYPE][index],separador="=", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSCRIBER_ANALYSIS_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET",valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCA",valor=dataframe[PCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CANA",valor=dataframe[CANA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CT",valor=dataframe[CT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SP",valor=dataframe[SP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SDTYPE",valor=dataframe[SDTYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNL",valor=dataframe[MNL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHECK",valor=dataframe[CHECK][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # RMK MODIFY SUBDESTINATION DATA      :
                    # ZRMK:NSDEST=ANNDILO:RC=APR;
                    """
                        RMK: (NSDEST = <subdestination name> |
                        SDEST = <subdestination number>):
                        (NAME = <new subdestination name> |
                        SP = <seizure point> |
                        CT = <call type> |
                        (ROU = <route number> |
                        SPR = <special route number> |

                        SAN = [<area code> | 0 def] |
                        ANN = <announcement specifier> |
                        PCA = <preconnection announcement index> <optional> |
                        SSET = <service set> <optional>) |

                        RC = <releasing case> |
                        SRCL = <subdestination restriction class> |
                        CANA = <chargeability of preconnection announcement> <optional> |
                        MNL = <minimum number length>|
                        SSQT = <signalling sequence type> <optional>|
                        LANGID = <language identifier> <optional>)...,
                        [CHECK = [<checking of associated analyses> | N def]];
                    """
                    if str(dataframe[NSDEST][index]) != "nan":
                        mml_command = "ZRMK:"
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SDEST",valor=dataframe[SDEST][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SP",valor=dataframe[SP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CT",valor=dataframe[CT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PCA",valor=dataframe[PCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET",valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RC",valor=dataframe[RC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SRCL",valor=dataframe[SRCL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CANA",valor=dataframe[CANA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNL",valor=dataframe[MNL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSQT",valor=dataframe[SSQT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LANGID",valor=dataframe[LANGID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHECK",valor=dataframe[CHECK][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1



            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == 'time_controlled_routing':
            #-------------------------------# COMANDOS MML #-------------------------------#
            #              RT - Time Controlled Routing
            # RTI INTERROGATE TIME CONTROLLED ROUTING :   ZRTI:TCN=2;
            # RTC CREATE TIME CONTROLLED ROUTING      :   ZRTC:TCN=2:DAY=1,CHT=6-00&21-00&00-00&00-00,NDEST=SPR2176&ANNDILO,NFDEST=ANNDILO:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN9817598","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'TIME_CONTROL_NUMBER_-TCN-',  'DAY_CLASS_-DAY-', 'PHASE_-PH-', 'CHANGE_TIME_-CHT-',
                      'NUMBER_OF_DESTINATION_-DEST-', 'NAME_OF_DESTINATION_-NDEST-', 'CHANGE_TIME_2', 'DESTINATION_2', 'CHANGE_TIME_3',
                      'DESTINATION_3', 'CHANGE_TIME_4', 'DESTINATION_4', 'NUMBER_OF_FIXED_DESTINATION_-FDEST-',
                      'NAME_OF_FIXED_DESTINATION_-NFDEST-' ]

            TCN = llaves[2]
            DAY = llaves[3]
            PH = llaves[4]
            CHT = llaves[5]
            DEST = llaves[6]
            NDEST = llaves[7]
            CHANGE_TIME_2= llaves[8]
            DESTINATION_2= llaves[9]
            CHANGE_TIME_3= llaves[10]
            DESTINATION_3= llaves[11]
            CHANGE_TIME_4= llaves[12]
            DESTINATION_4= llaves[13]
            FDEST = llaves[14]
            NFDEST = llaves[15]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                clase = ""

                cont=0
                for index, row in dataframe.iterrows():

                    # ZRTI:TCN=2;
                    """
                        RTI: [ TCN = [<time control number>... |
                        <all time controls> def ] ];
                    """
                    if str(dataframe[TCN][index]) != clase :
                        clase = str(dataframe[TCN][index])
                        mml_command_activate = "ZRTI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TCN",valor=dataframe[TCN][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZRTC:TCN=2:DAY=1,CHT=6-00&21-00&00-00&00-00,NDEST=SPR2176&ANNDILO,NFDEST=ANNDILO:;
                    """
                        RTC: [TCN = [<time control number> |
                        <first free time control number> def] ]:
                        [DAY = [<day class> |
                        1 def] ],
                        CHT = <change time>... ,
                        (DEST = <destination number>... |
                        NDEST = <destination name>... ) ,
                        (FDEST = <number of fixed destination> |
                        NFDEST = <name of fixed destination> ) ;
                    """
                    if str( dataframe[TCN][index] ) != "nan" :
                        mml_command = "ZRTC:"
                        mml_command = Core.formar_mml(mml_command, parametro="TCN",valor=dataframe[TCN][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DAY",valor=dataframe[DAY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHT",valor=dataframe[CHT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEST",valor=dataframe[DEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FDEST",valor=dataframe[FDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NFDEST",valor=dataframe[NFDEST][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
        return 0
