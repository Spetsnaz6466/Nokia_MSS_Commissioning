from core import *

class In_Services(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        Lectura de hoja por condicon, creacion de comandos MML & salvado a archivo TXT
        archivo = Nombre del Datafill
        llave = Nombre de la categoria de comando por ejem: TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico, cliente, elemento
        """

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # hojas_categoria contiene las hojas bajo esta categoria
        hojas_categoria =  [ 'in_attribute_final_result',  'in_attribute_subanalysis', 'in_parameter_handling',
                            'in_service_set_definition',   'in_trigger_key_definition']
        if hoja not in hojas_categoria:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        if hoja == 'in_parameter_handling':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion = ['ETSI'],key=3, df_version= df_version)
        else:
            dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #print(dataframe.keys())
        # Core.variable_llaves(self, dataframe)

        if hoja == "in_attribute_final_result":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              RQ - Attribute Analysis Handling
            # RQQ INTERROGATE FINAL RESULT(S)        :   ZRQQ:IN,IPDU;
            # RQS CREATE INTELLIGENT NETWORK RESULT  :   ZRQS:IPDU,CONT:SSET=0,SUPPTRIG=#,PHASE=#,DPMOD=#,SCPSET=#,ODC=#,RGENQ=#,PREPRUN=#,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN0976468","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_FINAL_RESULT', 'MAIN_RESULT',
                      'SERVICE_SET_INDEX_-SSET-', 'TRIGGER_SUPPRESSION_-SUPPTRIG-',
                      'CAMEL_PHASE_MODIFICATION_-PHASE-', 'DP_MODIFICATION_-DPMOD-',
                      'SCP_PARAMETER_SET_-SCPSET-', 'EXACT_CALLING_PARTY_CATEGORY_-EXACAT-',
                      'DEFAULT_CALL_HANDLING_PARAMETER_-DEFCH-',
                      'ORIGINAL_DIALING_CLASS_-ODC-', 'CAUSE_CODE_-CAUSE-',
                      'RINGING_GROUP_ENQUIRY_-RGENQ-', 'REUSE_OCSI_IN_DP2_-REUSECSI-',
                      'PREPAID_SERVICE_IS_RUNNING_-PREPRUN-', 'RATEGRP', 'SUPPRO', 'CALL_SETUP']

            NAME_OF_FINAL_RESULT= llaves[2]
            MAIN_RESULT= llaves[3]
            SSET = llaves[4]
            SUPPTRIG = llaves[5]
            PHASE = llaves[6]
            DPMOD = llaves[7]
            SCPSET = llaves[8]
            EXACAT = llaves[9]
            DEFCH = llaves[10]
            ODC = llaves[11]
            CAUSE = llaves[12]
            RGENQ = llaves[13]
            REUSECSI = llaves[14]
            PREPRUN = llaves[15]
            RATEGRP= llaves[16]
            SUPPRO= llaves[17]
            CALL_SETUP= llaves[18]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                spc = ""
                cont=0

                for index, row in dataframe.iterrows():

                    # RQQ INTERROGATE FINAL RESULT(S)
                    # ZRQQ:IN,IPDU;
                    """
                        RQQ: ( AIF | CHA | EOS | ROU | IN | SERV ) ,
                        [ <name of final result> | <all> def ] ;
                    """
                    if str(dataframe[NAME_OF_FINAL_RESULT][index]) != 'nan' :
                        mml_command_activate = "ZRQQ:IN,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RQS CREATE INTELLIGENT NETWORK RESULT
                    # ZRQS:IPDU,CONT:SSET=0,SUPPTRIG=#,PHASE=#,DPMOD=#,SCPSET=#,ODC=#,RGENQ=#,PREPRUN=#,:;
                    """
                        RQS: <name of final result>:
                        [SSET=<service set index> | 0 def ],
                        [SUPPTRIG= Y | # def ],
                        [PHASE=<CAMEL phase> | # def ],
                        [DPMOD=<DP modification> | # def ],
                        [SCPSET=<SCP parameter set> | # def ],
                        [EXACAT=<exact calling party category> | # def ],
                        [DEFCH=<default call handling parameter> | # def ],
                        [ODC=<original dialling class> | # def ],
                        [RGENQ=<ringing group enquiry> | # def ],
                        [REUSECSI=<reuse OCSI in DP2> | N def ],
                        [PREPRUN=<prepaid service is running> | # def <option> ],
                        [TADSINST=<TADS instruction> | # def <option>],
                        [IMRGINST=<Implicit registration instruction> | # def <option>];
                    """
                    if str( dataframe[NAME_OF_FINAL_RESULT][index] ) != 'nan' :
                        mml_command = "ZRQS:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=",CONT:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSET", valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUPPTRIG", valor=dataframe[SUPPTRIG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PHASE", valor=dataframe[PHASE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DPMOD",valor=dataframe[DPMOD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCPSET",valor=dataframe[SCPSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EXACAT",valor=dataframe[EXACAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFCH",valor=dataframe[DEFCH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CAUSE",valor=dataframe[CAUSE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RGENQ",valor=dataframe[RGENQ][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REUSECSI",valor=dataframe[REUSECSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PREPRUN",valor=dataframe[PREPRUN][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "in_parameter_handling":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              OE - IN Protocol Parameter Handling
            # ZOEM, ZOEL, ZOEO, ZOEP
            # OEP PRINTOUT DEFAULT IN PARAMETERS   :   ZOEP:PROTOCOL=INAP;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986491","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'PROTOCOL_ID', 'STANDARD_OF_TCAP',
                      'STANDARD_OF_SCCP_ADDRESS', 'DISABLE_LINKERS']

            PROTOCOL_ID= llaves[2]
            TCAP= llaves[3]
            ADDR= llaves[4]
            DISABLE_LINKERS= llaves[5]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0
                for index, row in dataframe.iterrows():

                    # OEP PRINTOUT DEFAULT IN PARAMETERS
                    # ZOEP:PROTOCOL=INAP;
                    """
                    OEP:PROTOCOL=<protocol id> | INAP def;
                    """
                    if str(dataframe[PROTOCOL_ID][index]) != 'nan' :
                        mml_command_activate = "ZOEP:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="PROTOCOL",valor=dataframe[PROTOCOL_ID][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1
                    #
                    """
                     OEM: (PROTOCOL=<protocol id> | INAP def,
                     TCAP=<standard of TCAP><option> |
                     ADDR=<standard of SCCP address><option>)...;
                    """
                    if str( dataframe[PROTOCOL_ID][index] ) != 'nan' :
                        mml_command = "ZOEM:"
                        mml_command = Core.formar_mml(mml_command, parametro="PROTOCOL", valor=dataframe[PROTOCOL_ID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TCAP", valor=dataframe[TCAP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR", valor=dataframe[ADDR][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "in_service_set_definition":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              RG - Trigger and Service Set Handling
            # RGI INTERROGATE TRIGGER OR SERVICE SET :   ZRGI:S:25;
            # RGS CREATE SERVICE SET                 :   ZRGS:SSET=SRBT,IDX=25,:SRBTVE01TRG1,SRBTVE01TRG2:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986776","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SERVICE_SET', 'Unnamed: 3',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_1', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_2',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_3', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_4',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_5', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_6',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_7', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_8',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_9', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_10',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_11', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_12',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_13', 'TRIGGER_NAME_OR_N-CSI_-INDEX-_14',
                      'TRIGGER_NAME_OR_N-CSI_-INDEX-_15']


            SSET= llaves[2]
            IDX= llaves[3]
            INDEX_1 = llaves[4]
            INDEX_2 = llaves[5]
            INDEX_3 = llaves[6]
            INDEX_4 = llaves[7]
            INDEX_5 = llaves[8]
            INDEX_6 = llaves[9]
            INDEX_7 = llaves[10]
            INDEX_8 = llaves[11]
            INDEX_9 = llaves[12]
            INDEX_10 = llaves[13]
            INDEX_11 = llaves[14]
            INDEX_12 = llaves[15]
            INDEX_13 = llaves[16]
            INDEX_14 = llaves[17]
            INDEX_15 = llaves[18]


            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # RGI INTERROGATE TRIGGER OR SERVICE SET
                    # ZRGI:S:25;
                    """
                    RGI: [ <object type> | A def ] :
                    [ <trigger identifier> |
                    <service set identifier> | <all> def ];
                    """
                    if str(dataframe[IDX][index]) != 'nan' :
                        mml_command_activate = "ZRGI:S:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[IDX][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RGS CREATE SERVICE SET
                    # ZRGS:SSET=SRBT,IDX=25,:SRBTVE01TRG1,SRBTVE01TRG2:;
                    """
                    RGS: ( SSET = <service set name>
                    IDX = <service set index> )...{max 15} :
                    [ <trigger identifier n> ]...;
                    """
                    if str( dataframe[IDX][index] ) != 'nan' :
                        mml_command = "ZRGS:"
                        mml_command = Core.formar_mml(mml_command, parametro="SSET", valor=dataframe[SSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IDX", valor=dataframe[IDX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_5][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_6][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_7][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_8][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_9][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_10][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_11][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_12][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_13][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_14][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[INDEX_15][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "in_trigger_key_definition":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              RG - Trigger and Service Set Handling
            # RGI INTERROGATE TRIGGER OR SERVICE SET   :   RGI INTERROGATE TRIGGER OR SERVICE SET :   ZRGI:T:HOMINGTRG:;
            # RGC CREATE TRIGGER   :   ZRGC:TRG=HOMINGTRG,IDX=50,:SKEY=110,DP=12,PRT=BEF-1,BCSM=GATE,ST=ACT,FOP=CON,AP=CAP2,OMPC=ALW,STOC=DSB,OMCS=ALW,SEOC=DSB,TD=NO,SS7=DEF,ARI=NO,::AL=T,GT=573103154431,GTI=4,NP=1,NAI=4,:;

            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986776","green"))

            llaves =[ 'Unnamed: 0', 'ACTION $', 'TRIGGER_TYPE', 'TRIGGER_NAME_-TRG-', 'TRIGGER_INDEX_-IDX-', 'SERVICE_KEY_-SKEY-', 'EXECUTE_IN_ATTRIBUTE_ANALYSIS_-INANA-',
                     'TRIGGER_DETECTION_POINT_-DP-', 'TRIGGER_PRIORITY_-PRT-', 'TYPE_OF_BCSM_-BCSM-', 'TRIGGER_STATUS_-ST-', 'OPERATION_AFTER_FAILURE_-FOP-',
                     'APPLICATION_CONTEXT_-AC-', 'APPLICATION_PROTOCOL_-AP-', 'ANALYSIS_TREE_SELECTION_-ATS-', 'OPER._IN_MULTIPLE_POINT_OF_CONTROL_ENVIRONMENT_-OMPC-',
                     'STARTING_OF_OTHER_CONTROLLING_SERVICES_-STOC-', 'OPER._IN_MULTIPLE_CONTR._SERV._REQ._IN_SAME_DP_-OMCS-', 'STARTING_OF_OTHER_CONTR._SERV._IN_SAME_DP_-SEOC-',
                     'ENABLE_TRIGGER_DEACTIVATION_-TD-', 'SS7_STACK_SELECTION_-SS7-', 'ASSIST_REQUEST_INSTRUCTION_-ARI-', 'AVAILABILITY_STATUS_-AS-', 'CRITERIA_OPERATOR_-OPER-',
                     'NUMBER_OF_DIGITS_-ND-', 'TIME-OUT_-TIME-', 'CAUSE_VALUE_1_-C1-', 'CAUSE_VALUE_2_-C2-', 'CAUSE_VALUE_3_-C3-',  'CAUSE_VALUE_4_-C4-',
                     'CAUSE_VALUE_5_-C5-', 'MATCHING_DIGIT_STRING_-STR-', 'NUMBER_TYPE_OF_THE_MATCHING_DIGIT_STRING_-STON-', 'REMOVED_DIGITS_FROM_THE_MATCHING_DIGIT_STRING_-SCUT-',
                     'INDEX_OF_MATCHING_DIGIT_STRING_-SIDX-', 'UNMATCHING_DIGIT_STRING_-NSTR-', 'NUMBER_TYPE_OF_THE_UNMATCHING_DIGIT_STRING_-NTON-',
                     'REMOVED_DIGITS_FROM_THE_UNMATCHING_DIGIT_STRING_-NCUT-', 'INDEX_OF_THE_UNMATCHING_DIGIT_STRING_-NIDX-', 'MATCHING_CALLING_PARTY_NUMBER_-CGN-',
                     'NUMBER_TYPE_OF_THE_MATCHING_CALLING_PARTY_NUMBER_-CTON-', 'NUMBER_SOURCE_OF_THE_MATCHING_CALLING_PARTY_NUMBER_-NS-', 'UNMATCHING_CALLING_PARTY_NUMBER_-NCGN-',
                     'NUMBER_TYPE_OF_THE_UNMATCHING_CALLING_PARTY_NUMBER_-NCTON-', 'NUMBER_SOURCE_OF_THE_UNMATCHING_CALLING_PARTY_NUMBER_-NNS-', 'MATCHING_VLR_ADDRESS_-VLR-',
                     'NUMBER_TYPE_OF_THE_MATCHING_VLR_ADDRESS_-VTON-', 'INDEX_OF_THE_MATCHING_VLR_ADDRESS_-VIDX-','UNMATCHING_VLR_ADDRESS_-NVLR-', 'TYPE_OF_NUMBER_OF_UNMATCH._VLR_ADDRESS_-NVTON-',
                     'INDEX_OF_THE_UNMATCHING_VLR_ADDRESS_-NVIDX-', 'SCP_ADDRESS_LOCATION_-AL-', 'GLOBAL_TITLE_-GT-', 'ALTERNATIVE_GLOBAL_TITLE_-AGT-', 'GLOBAL_TITLE_INDICATOR_-GTI-',
                     'TRANSLATION_TYPE_-TT-', 'NUMBERING_PLAN_-NP-', 'NATURE_OF_ADDRESS_-NAI-', 'ALTERNATIVE_GLOBAL_TITLE_INDICATOR_-AGTI-', 'ALTERNATIVE_TRANSLATION_TYPE_-ATT-',
                     'ALTERNATIVE_NUMBERING_PLAN_-ANP-', 'ALTERNATIVE_NATURE_OF_ADDRESS_-ANAI-', 'SHORT_SCP_TIME-OUT_-STMR-', 'MEDIUM_SCP_TIME-OUT_-MTMR-', 'SCP_PARAMETER_SET_-SCPSET-',
                     'FULLY_QUALIFIED_DOMAIN_NAME_-FQDN-', 'REQUEST_URI_-RU-', 'USER_NAME_-UN-', 'PASSWORD_-PSW-', 'PRESENCE_SERVER_TIME-OUT_-PSQT-', 'PRIMARY_OCS_PARAMETER_SET_-POCSET-',
                     'SECONDARY_OCS_PARAMETER_SET_-SOCSET-']

            TRIGGER_TYPE= llaves[2]
            TRG = llaves[3]
            IDX = llaves[4]
            SKEY = llaves[5]
            INANA = llaves[6]
            DP = llaves[7]
            PRT = llaves[8]
            BCSM = llaves[9]
            ST = llaves[10]
            FOP = llaves[11]
            AC = llaves[12]
            AP = llaves[13]
            ATS = llaves[14]
            OMPC = llaves[15]
            STOC = llaves[16]
            OMCS = llaves[17]
            SEOC = llaves[18]
            TD = llaves[19]
            SS7 = llaves[20]
            ARI = llaves[21]
            AS = llaves[22]
            OPER = llaves[23]
            ND = llaves[24]
            TIME = llaves[25]
            C1 = llaves[26]
            C2 = llaves[27]
            C3 = llaves[28]
            C4 = llaves[29]
            C5 = llaves[30]
            STR = llaves[31]
            STON = llaves[32]
            SCUT = llaves[33]
            SIDX = llaves[34]
            NSTR = llaves[35]
            NTON = llaves[36]
            NCUT = llaves[37]
            NIDX = llaves[38]
            CGN = llaves[39]
            CTON = llaves[40]
            NS = llaves[41]
            NCGN = llaves[42]
            NCTON = llaves[43]
            NNS = llaves[44]
            VLR = llaves[45]
            VTON = llaves[46]
            VIDX = llaves[47]
            NVLR = llaves[48]
            NVTON = llaves[49]
            NVIDX = llaves[50]
            AL = llaves[51]
            GT = llaves[52]
            AGT = llaves[53]
            GTI = llaves[54]
            TT = llaves[55]
            NP = llaves[56]
            NAI = llaves[57]
            AGTI = llaves[58]
            ATT = llaves[59]
            ANP = llaves[60]
            ANAI = llaves[61]
            STMR = llaves[62]
            MTMR = llaves[63]
            SCPSET = llaves[64]
            FQDN = llaves[65]
            RU = llaves[66]
            UN = llaves[67]
            PSW = llaves[68]
            PSQT = llaves[69]
            POCSET = llaves[70]
            SOCSET = llaves[71]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # RGI INTERROGATE TRIGGER OR SERVICE SET
                    # ZRGI:T:HOMINGTRG:;
                    """
                        RGI: [ <object type> | A def ] :
                        [ <trigger identifier> |
                        <service set identifier> | <all> def ];
                    """
                    if str(dataframe[TRG][index]) != 'nan' :
                        mml_command_activate = "ZRGI:T:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[TRG][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RGC CREATE TRIGGER
                    # ZRGC:TRG=HOMINGTRG,IDX=50,:SKEY=110,DP=12,PRT=BEF-1,BCSM=GATE,ST=ACT,FOP=CON,AP=CAP2,OMPC=ALW,STOC=DSB,OMCS=ALW,SEOC=DSB,TD=NO,SS7=DEF,ARI=NO,::AL=T,GT=573103154431,GTI=4,NP=1,NAI=4,:;
                    """
                        RGC: ( TRG = <trigger name> | IDX = <trigger index> )... :   SKEY = <service key>,
                        DP = <trigger detection point>,[ ST = [ PASS | ACT def ] |
                        PRT = ( NORM | BEF | AFT ) |
                        FOP = [ CON | CLE def | RET] |
                        AC = [ NO | YES def ] |
                        BCSM = [ ORIG | FORW | TERM | GATE | ANY def ] |
                        ATS = [ ORIG | EORG | INTR def ] <optional> |
                        AP = [ CAP2-CAP4|RBIC|SRBT|ICT|MCL|VRBT|MRBT|ASRT|VMST|
                        ANCH|MOH|ACRR|SHUNT|MSSADV|RO|SCCRES|S7MP|CS2|CS1 def ] |
                        OMPC = [ COND | ALW | NOT def ] |
                        STOC = [ ENB | DSB def ] |
                        OMCS = [ COND | ALW | NOT def ] |
                        SEOC = [ ENB | DSB def ] |
                        TD = [ YES | NO def ] |
                        SS7 = [ ETSI | ANSI | HYBR | DEF def ] |
                        ARI = [ YES | NO def ] <optional> |
                        AS = [ AVA | NAV | DIS | NAD | NOE ] <optional>|
                        INANA = [ YES | NO def ] <optional> ]... :
                        [ OPER = ( AND | OR def )
                        ND = <number of digits>
                        TIME = <time-out>
                        C1 = <cause value>
                        C2 = <cause value>
                        C3 = <cause value>
                        C4 = <cause value>
                        C5 = <cause value>
                        STR = <matching digit string>
                        STON = [ INT | NAT | SUB | NOE | UNK def ] |
                        SCUT = <removed digits from matching digit str> <optional>
                        NSTR = <unmatching digit string>
                        NTON = [ INT | NAT | SUB | NOE | UNK def ] |
                        NCUT = <removed digits from unmatching digit string>
                        CGN = <matching calling party number>
                        CTON = [ INT | NAT | SUB | NOE | UNK def ] |
                        NS = [ A | C def ] |
                        NCGN = <unmatching cgn>
                        NCTON = [ INT | NAT | SUB | NOE | UNK def ] |
                        NNS = [ A | C def ] |
                        VLR = <matching VLR address>
                        VTON = [ INT | NAT | SUB | NOE | UNK def ] |
                        NVLR = <unmatching VLR address>
                        NVTON = [ INT | NAT | SUB | NOE | UNK def ]... :
                        AL = [ T | A | B | O ],
                        GT = <global title>,
                        AGT = <alternative global title>,
                        [ GTI = ( <global title indicator> | 4 def )
                        TT = ( <translation type> | 0 def )
                        NP = ( <numbering plan> | 1 def )
                        NAI = ( <nature of address> | 4 def )
                        AGTI = ( <alternative global title indicator> | 4 def )
                        ATT = ( <alternative translation type> | 0 def )
                        ANP = ( <alternative numbering plan> | 1 def )
                        ANAI = ( <alternative nature of address> | 4 def )
                        STMR = ( <short scp time-out> | 20 def )
                        MTMR = ( <medium scp time-out> | 20 def )
                        SCPSET = ( <scp parameter set> ) <optional>
                        POCSSET = ( <primary OCS parameter set> ) <optional>
                        SOCSSET = ( <secondary OCS parameter set> ) <optional> ]...;
                    """
                    if str( dataframe[TRG][index] ) != 'nan' :
                        mml_command = "ZRGC:"
                        mml_command = Core.formar_mml(mml_command, parametro="TRG", valor=dataframe[TRG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IDX", valor=dataframe[IDX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SKEY", valor=dataframe[SKEY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DP", valor=dataframe[DP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ST", valor=dataframe[ST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRT", valor=dataframe[PRT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FOP", valor=dataframe[FOP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AC", valor=dataframe[AC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BCSM", valor=dataframe[BCSM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATS", valor=dataframe[ATS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AP", valor=dataframe[AP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OMPC", valor=dataframe[OMPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STOC", valor=dataframe[STOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OMCS", valor=dataframe[OMCS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SEOC", valor=dataframe[SEOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TD", valor=dataframe[TD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SS7", valor=dataframe[SS7][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARI", valor=dataframe[ARI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AS", valor=dataframe[AS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INANA", valor=dataframe[INANA][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPER", valor=dataframe[OPER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ND", valor=dataframe[ND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIME", valor=dataframe[TIME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C1", valor=dataframe[C1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C2", valor=dataframe[C2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C3", valor=dataframe[C3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C4", valor=dataframe[C4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C5", valor=dataframe[C5][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STR", valor=dataframe[STR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STON", valor=dataframe[STON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCUT", valor=dataframe[SCUT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSTR", valor=dataframe[NSTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NTON", valor=dataframe[NTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCUT", valor=dataframe[NCUT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGN", valor=dataframe[CGN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CTON", valor=dataframe[CTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NS", valor=dataframe[NS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCGN", valor=dataframe[NCGN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCTON", valor=dataframe[NCTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NNS", valor=dataframe[NNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLR", valor=dataframe[VLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VTON", valor=dataframe[VTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NVLR", valor=dataframe[NVLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NVTON", valor=dataframe[NVTON][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AL", valor=dataframe[AL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GT", valor=dataframe[GT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AGT", valor=dataframe[AGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTI", valor=dataframe[GTI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TT", valor=dataframe[TT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP", valor=dataframe[NP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAI", valor=dataframe[NAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AGTI", valor=dataframe[AGTI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATT", valor=dataframe[ATT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANP", valor=dataframe[ANP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANAI", valor=dataframe[ANAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STMR", valor=dataframe[STMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MTMR", valor=dataframe[MTMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCPSET", valor=dataframe[SCPSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="POCSSET", valor=dataframe[POCSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCSSET", valor=dataframe[SOCSET][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont




        if hoja == "in_attribute_subanalysis":

            #-------------------------------# COMANDOS MML #-------------------------------#

            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986776","green"))



            llaves = ['Unnamed: 0', 'ACTION $', 'TYPE_OF_ATTRIBUTE_ANALYSIS',
                        'NAME_OF_SUBANALYSIS !', 'MODIFICATION_INSTRUCTIONS !',
                        'POSITION_OF_SUBANALYSIS', 'NUMBER_-NBR-', 'STATE_OF_SUBANALYSIS',
                        'TYPE_OF_NUMBER_-TON-', 'DIGITS_-DIG-', 'CALLING_PARTY_CATEGORY_-ACAT-',
                        'CALLING_PARTY_ROUTING_CATEGORY_-AROUTC-',
                        'CALLED_PARTY_ROUTING_CATEGORY_-BROUTC-',
                        'REDIRECTING_PARTY_ROUTING_CATEGORY_-RROUTC-',
                        'INCOMING_CIRCUIT_GROUP_ORIGIN_INDICATOR_-IGOR-',
                        'EXACT_CALLING_PARTY_CATEGORY_-AEXCAT-',
                        'ORIGINAL_DIALLING_CLASS_-ODC-', 'OPERATOR_DETERMINED_BARRING_-ODB-',
                        'APPLICATION_PROTOCOL_-AP-',
                        'CALLING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-AADDRC-',
                        'CALLED_PARTY_ADDITIONAL_ROUTING_CATEGORY_-BADDRC-',
                        'REDIRECTING_PARTY_ADDITIONAL_ROUTING_CATEGORY_-RADDRC-',
                        'CALLING_PARTY_EMLPP_PRIORITY_-AEMLPP-',
                        'BASIC_CALL_STATE_MODEL_TYPE_-BCSM-', 'SERVICE_KEY_-SKEY-',
                        'SCP_ADDRESS_-SCP-', 'PLMN_SPECIFIC_SUPPLEMENTARY_SERVICE_CODES_-OSSS-',
                        'TRIGGER_DETECTION_POINT_-TDP-', 'CALLING_PARTY_ROAMING_STATUS_-AROAM-',
                        'CALLED_PARTY_ROAMING_STATUS_-BROAM-', 'SERVICE_CLASS_-SCLASS-',
                        'SERVICE_INFO_-SERVINFO-',
                        'NUMBER_OF_DIGITS_IN_CALLING_NUMBER_-CLINOD-',
                        'NUMBER_OF_DIGITS_IN_CALLED_NUMBER_-CDNOD-',
                        'SEND_COMPLETE_STATUS_OF_CALLED_NUMBER_-CDCOMP-',
                        'NUMBER_OF_DIGITS_IN_REDIRECTING_NUMBER_-REDIRNOD-',
                        'IMSI_OF_CALLING_SUBSCRIBER_-CGIMSI-',
                        'IMSI_OF_CALLED_SUBSCRIBER_-CDIMSI-',
                        'IMSI_OF_REDIRECTING_SUBSCRIBER_-RGIMSI-',
                        'IN_DIALOG_STARTED_-INDIALOG-',
                        'SUBTYPE_OF_THE_IN_ATTRIBUTE_ANALYSIS_-SUBTYPE-',
                        'EXACT_CALLING_PARTY_CATEGORY_ORIGIN_-EXACATOR-',
                        'REDIRECT_ROAMING_STATUS_-RROAM-',
                        'RINGING_GROUP_ENQUIRY_SUPPRESSION_INFORMATION_-SKIPRGE-',
                        'RINGING_GROUP_MEMBER_AS_EMBEDDED_GROUP-EMBGRP-',
                        'UNCONDITIONAL_CALL_FORWARDING_IS_PENDING_-CFPNDNG-', 'SSBARRING',
                        'PSSSC', 'RESULT_OF_ANALYSIS_-_RES', 'RESULT_OF_ANALYSIS_-_ANA',
                        'DEFAULT_RESULT_OF_ANALYSIS_-_DEFRES',
                        'DEFAULT_RESULT_OF_ANALYSIS_-_DEFANA',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKRES',
                        'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKANA',
                        'ICS_ORIGINATING_CALL_-ICSORIG-', 'ICS_TERMINATING_CALL_-ICSTERM-',
                        'CALL_BEARER_TYPE_-CBTYPE-', 'PREMTRF']


            TYPE_OF_ATTRIBUTE_ANALYSIS= llaves[2]
            NAME_OF_SUBANALYSIS= llaves[3]
            MODIFICATION_INSTRUCTIONS= llaves[4]
            POSITION_OF_SUBANALYSIS= llaves[5]
            NBR = llaves[6]
            STATE_OF_SUBANALYSIS= llaves[7]
            TON = llaves[8]
            DIG = llaves[9]
            ACAT = llaves[10]
            AROUTC = llaves[11]
            BROUTC = llaves[12]
            RROUTC = llaves[13]
            IGOR = llaves[14]
            AEXCAT = llaves[15]
            ODC = llaves[16]
            ODB = llaves[17]
            AP = llaves[18]
            AADDRC = llaves[19]
            BADDRC = llaves[20]
            RADDRC = llaves[21]
            AEMLPP = llaves[22]
            BCSM = llaves[23]
            SKEY = llaves[24]
            SCP = llaves[25]
            OSSS = llaves[26]
            TDP = llaves[27]
            AROAM = llaves[28]
            BROAM = llaves[29]
            SCLASS = llaves[30]
            SERVINFO = llaves[31]
            CLINOD = llaves[32]
            CDNOD = llaves[33]
            CDCOMP = llaves[34]
            REDIRNOD = llaves[35]
            CGIMSI = llaves[36]
            CDIMSI = llaves[37]
            RGIMSI = llaves[38]
            INDIALOG = llaves[39]
            SUBTYPE = llaves[40]
            EXACATOR = llaves[41]
            RROAM = llaves[42]
            SKIPRGE = llaves[43]
            EMBGRP = llaves[44]
            CFPNDNG = llaves[45]
            SSBARRING= llaves[46]
            PSSSC= llaves[47]
            RESULT_OF_ANALYSIS_ = llaves[48]
            RESULT_OF_ANALYSIS_ = llaves[49]
            DEFAULT_RESULT_OF_ANALYSIS_ = llaves[50]
            DEFAULT_RESULT_OF_ANALYSIS_ = llaves[51]
            RESULT_OF_UNKNOWN_ATTRIBUTE_ = llaves[52]
            RESULT_OF_UNKNOWN_ATTRIBUTE_ = llaves[53]
            ICSORIG = llaves[54]
            ICSTERM = llaves[55]
            CBTYPE = llaves[56]
            PREMTRF= llaves[57]


            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # ZRGI:T:HOMINGTRG:;
                    """
                    RGI: [ <object type> | A def ] :
                    [ <trigger identifier> |
                    <service set identifier> | <all> def ];
                    """
                    """if str(dataframe[TRG][index]) != 'nan' :
                        mml_command_activate = "ZRGI:T:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[TRG][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1"""

                    # ZRGC:TRG=HOMINGTRG,IDX=50,:SKEY=110,DP=12,PRT=BEF-1,BCSM=GATE,ST=ACT,FOP=CON,AP=CAP2,OMPC=ALW,STOC=DSB,OMCS=ALW,SEOC=DSB,TD=NO,SS7=DEF,ARI=NO,::AL=T,GT=573103154431,GTI=4,NP=1,NAI=4,:;
                    """
                    RGC: ( TRG = <trigger name> | IDX = <trigger index> )... :   SKEY = <service key>,
                    DP = <trigger detection point>,[ ST = [ PASS | ACT def ] |
                    PRT = ( NORM | BEF | AFT ) |
                    FOP = [ CON | CLE def | RET] |
                    AC = [ NO | YES def ] |
                    BCSM = [ ORIG | FORW | TERM | GATE | ANY def ] |
                    ATS = [ ORIG | EORG | INTR def ] <optional> |
                    AP = [ CAP2-CAP4|RBIC|SRBT|ICT|MCL|VRBT|MRBT|ASRT|VMST|
                    ANCH|MOH|ACRR|SHUNT|MSSADV|RO|SCCRES|S7MP|CS2|CS1 def ] |
                    OMPC = [ COND | ALW | NOT def ] |
                    STOC = [ ENB | DSB def ] |
                    OMCS = [ COND | ALW | NOT def ] |
                    SEOC = [ ENB | DSB def ] |
                    TD = [ YES | NO def ] |
                    SS7 = [ ETSI | ANSI | HYBR | DEF def ] |
                    ARI = [ YES | NO def ] <optional> |
                    AS = [ AVA | NAV | DIS | NAD | NOE ] <optional>|
                    INANA = [ YES | NO def ] <optional> ]... :
                    [ OPER = ( AND | OR def )
                    ND = <number of digits>
                    TIME = <time-out>
                    C1 = <cause value>
                    C2 = <cause value>
                    C3 = <cause value>
                    C4 = <cause value>
                    C5 = <cause value>
                    STR = <matching digit string>
                    STON = [ INT | NAT | SUB | NOE | UNK def ] |
                    SCUT = <removed digits from matching digit str> <optional>
                    NSTR = <unmatching digit string>
                    NTON = [ INT | NAT | SUB | NOE | UNK def ] |
                    NCUT = <removed digits from unmatching digit string>
                    CGN = <matching calling party number>
                    CTON = [ INT | NAT | SUB | NOE | UNK def ] |
                    NS = [ A | C def ] |
                    NCGN = <unmatching cgn>
                    NCTON = [ INT | NAT | SUB | NOE | UNK def ] |
                    NNS = [ A | C def ] |
                    VLR = <matching VLR address>
                    VTON = [ INT | NAT | SUB | NOE | UNK def ] |
                    NVLR = <unmatching VLR address>
                    NVTON = [ INT | NAT | SUB | NOE | UNK def ]... :
                    AL = [ T | A | B | O ],
                    GT = <global title>,
                    AGT = <alternative global title>,
                    [ GTI = ( <global title indicator> | 4 def )
                    TT = ( <translation type> | 0 def )
                    NP = ( <numbering plan> | 1 def )
                    NAI = ( <nature of address> | 4 def )
                    AGTI = ( <alternative global title indicator> | 4 def )
                    ATT = ( <alternative translation type> | 0 def )
                    ANP = ( <alternative numbering plan> | 1 def )
                    ANAI = ( <alternative nature of address> | 4 def )
                    STMR = ( <short scp time-out> | 20 def )
                    MTMR = ( <medium scp time-out> | 20 def )
                    SCPSET = ( <scp parameter set> ) <optional>
                    POCSSET = ( <primary OCS parameter set> ) <optional>
                    SOCSSET = ( <secondary OCS parameter set> ) <optional> ]...;
                    """
                    """
                    if str( dataframe[TRG][index] ) != 'nan' :
                        mml_command = "ZRGC:"
                        mml_command = Core.formar_mml(mml_command, parametro="TRG", valor=dataframe[TRG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IDX", valor=dataframe[IDX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SKEY", valor=dataframe[SKEY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DP", valor=dataframe[DP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ST", valor=dataframe[ST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRT", valor=dataframe[PRT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FOP", valor=dataframe[FOP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AC", valor=dataframe[AC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BCSM", valor=dataframe[BCSM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATS", valor=dataframe[ATS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AP", valor=dataframe[AP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OMPC", valor=dataframe[OMPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STOC", valor=dataframe[STOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OMCS", valor=dataframe[OMCS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SEOC", valor=dataframe[SEOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TD", valor=dataframe[TD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SS7", valor=dataframe[SS7][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ARI", valor=dataframe[ARI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AS", valor=dataframe[AS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INANA", valor=dataframe[INANA][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPER", valor=dataframe[OPER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ND", valor=dataframe[ND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIME", valor=dataframe[TIME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C1", valor=dataframe[C1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C2", valor=dataframe[C2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C3", valor=dataframe[C3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C4", valor=dataframe[C4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="C5", valor=dataframe[C5][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STR", valor=dataframe[STR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STON", valor=dataframe[STON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCUT", valor=dataframe[SCUT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSTR", valor=dataframe[NSTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NTON", valor=dataframe[NTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCUT", valor=dataframe[NCUT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CGN", valor=dataframe[CGN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CTON", valor=dataframe[CTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NS", valor=dataframe[NS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCGN", valor=dataframe[NCGN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCTON", valor=dataframe[NCTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NNS", valor=dataframe[NNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLR", valor=dataframe[VLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VTON", valor=dataframe[VTON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NVLR", valor=dataframe[NVLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NVTON", valor=dataframe[NVTON][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AL", valor=dataframe[AL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GT", valor=dataframe[GT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AGT", valor=dataframe[AGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTI", valor=dataframe[GTI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TT", valor=dataframe[TT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP", valor=dataframe[NP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAI", valor=dataframe[NAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AGTI", valor=dataframe[AGTI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ATT", valor=dataframe[ATT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANP", valor=dataframe[ANP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANAI", valor=dataframe[ANAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STMR", valor=dataframe[STMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MTMR", valor=dataframe[MTMR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCPSET", valor=dataframe[SCPSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="POCSSET", valor=dataframe[POCSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCSSET", valor=dataframe[SOCSET][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

"""            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
