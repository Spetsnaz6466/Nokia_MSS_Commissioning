from core import *


class NW_AND_NE_Specific_Parameters(Core):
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
        hojas_categoria =  ['gsm_nw_and_ne_specific_numbers', 'msc_specific_number_range',
                            'network_and_ne_specific_numbers', 'plmn_parameters_msc_or_vlr', 'vlr_parameters']
        if hoja not in hojas_categoria:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0


        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        # Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "gsm_nw_and_ne_specific_numbers":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # WVS CREATE NETWORK AND NETWORK ELEMENT SPECIFIC NUMBER:        ZWVS:MCC=732:; ZWVS:CLI=3103154500:TON=NAT:;
            # WVI INTERROGATE NETWORK AND NETWORK ELEMENT SPECIFIC NUMBER:   ZWVI:MCC:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN0114587","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'TYPE_OF__SPECIFIC_NUMBER', 'DIGITS',
                      'NUMBERING_PLAN_-NP-', 'TYPE_OF_NUMBER_-TON-', 'A-NOTIFICATION_-AN-',
                      'B-NOTIFICATION_-BN-', 'CUSTOM_PARA1_NAME',
                      'SMSC_ADDRESS_FOR_VOLTE_NSDM_-VOLNSDM-', 'CUSTOM_PARA1_VALUE',
                      'ROUTING_NUMBER_FOR_FOREIGN_USER_-RNFOU-', 'CUSTOM_PARA2_NAME',
                      'ROUTING_NUMBER_FOR_HOME_USER_-RNHOU-', 'CUSTOM_PARA2_VALUE',
                      'CUSTOM_PARA3_NAME', 'CUSTOM_PARA3_VALUE', 'CUSTOM_PARA4_NAME',
                      'CUSTOM_PARA4_VALUE', 'REMARKS']

            # Asignacion de parametros
            TYPE_OF__SPECIFIC_NUMBER= llaves[2]
            DIGITS= llaves[3]
            NP = llaves[4]
            TON = llaves[5]
            AN = llaves[6]
            BN = llaves[7]
            CUSTOM_PARA1_NAME= llaves[8]
            VOLNSDM = llaves[9]
            CUSTOM_PARA1_VALUE= llaves[10]
            RNFOU = llaves[11]
            CUSTOM_PARA2_NAME= llaves[12]
            RNHOU = llaves[13]
            CUSTOM_PARA2_VALUE= llaves[14]
            CUSTOM_PARA3_NAME= llaves[15]
            CUSTOM_PARA3_VALUE= llaves[16]
            CUSTOM_PARA4_NAME= llaves[17]
            CUSTOM_PARA4_VALUE= llaves[18]
            REMARKS= llaves[19]

            if accion == 'CREATE':
                # Lista para almacenar comandos MML
                mml = []
                mml_review = []
                clase = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # WVI INTERROGATE NETWORK AND NETWORK ELEMENT SPECIFIC NUMBER:
                    # ZWVI:MCC:;
                    """
                        WVI: [MCC |
                        MNC |
                        EIR |
                        CLI |
                        MSC |
                        VLR |
                        OSN <option> |
                        NOPP <option> |
                        IOPP <option> |
                        CIC3P <option> |
                        CIC4P <option> |
                        DEFCA <option> |
                        EXCF <option> |
                        ESGMLC <option> |
                        SCADDR <option> |
                        WSCAPP <option> |
                        CMSISDN <option> |
                        CIMSI <option> |
                        CNID <option> |
                        TRIGSC <option> |
                        TRIGAC <option> |
                        TMSISDN <option> |
                        PROVAC <option> |
                        ICTRN <option> |
                        ICTSC <option> |
                        ICTTAR <option> |
                        MCLRN <option> |
                        MCLSC <option> |
                        MCLTAR <option> |
                        DGMLC <option> |
                        DIRECTSC <option> |
                        MCLAPPL <option> |
                        SCPA <option> |
                        VSUB <option> |
                        VMSC <option> |
                        VVLR <option> |
                        TUSCPA <option> |
                        SACRBT <option> |
                        SMSPREM <option> |
                        PREPMSRN <option> |
                        SMSMMSC <option> |
                        SMSMISDN <option> |
                        CNAPDB <option> |
                        OIPSMGW <option> |
                        VLRFQDN <option> |
                        VOLNSDM <option> |
                        RNFOU <option> |
                        RNHOU <option> |
                        <all> def];
                    """
                    if str(dataframe[TYPE_OF__SPECIFIC_NUMBER][index]) != clase :
                        clase = dataframe[TYPE_OF__SPECIFIC_NUMBER][index]
                        mml_command_activate = "ZWVI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="", valor=dataframe[TYPE_OF__SPECIFIC_NUMBER][index],separador=":;",comillas="")
                        mml_review.append(mml_command_activate)
                        cont+=1

                    # WVS CREATE NETWORK AND NETWORK ELEMENT SPECIFIC NUMBER:
                    # ZWVS:MCC=732:;
                    # ZWVS:CLI=3103154500:TON=NAT:;
                    """
                        WVS: (MCC=<mobile country code> |
                        MNC=<mobile network code> |
                        EIR=<EIR number> |
                        CLI=<default calling line identity> |
                        MSC=<MSS number> |
                        VLR=<VLR number>|
                        OSN=<operator service number IMSI><option> |
                        NOPP=<national operator prefix><option> |
                        IOPP=<international operator prefix><option> |
                        CIC3P=<three digit CIC prefix><option> |
                        CIC4P=<four digit CIC prefix><option> |
                        DEFCA=<PLMN default charging area><option> |
                        EXCF=<extra call forwarding number><option> |
                        ESGMLC=<GMLC address for emergency services><option> |
                        SCADDR=<SMSC address for welcome SM><option> |
                        WSCAPP=<SMSC application address><option> |
                        CMSISDN=<configurable MSISDN number><option> |
                        CIMSI=<configurable IMSI number><option> |
                        CNID=<core network node identifier><option> |
                        TRIGSC=<SMSC address for trigger SM><option> |
                        TRIGAC=<SMSC application address for trigger SM><option> |
                        TMSISDN=<common MSISDN number for trigger SM><option> |
                        PROVAC=<application address of self provision MO-SM><option> |
                        ICTRN=<route number for ICT service><option> |
                        ICTSC=<SMSC address for ICT service><option> |
                        ICTTAR=<Toolkit Application Reference for ICT service><option> |
                        MCLRN=<route number for MCL service><option> |
                        MCLSC=<SMSC address for MCL service><option> |
                        MCLTAR=<Toolkit Application Reference for MCL service><option> |
                        DGMLC=<default GMLC address for location services><option> |
                        DIRECTSC=<SMSC address for MSS delivered SM><option> |
                        MCLAPPL=<application Address for MCL service><option> |
                        SCPA=<SCP address requiring number formatting><option> |
                        VSUB=<virtual subscriber number for CORE INAP CS2 ICA calls><option> |
                        VMSC=<virtual MSS address><option> |
                        VVLR=<virtual VLR address><option> |
                        TUSCPA=<temporary unavailable SCP address><option> |
                        SACRBT=<service access code of RBT service><option> |
                        SMSPREM=<MO SMS prefix to be removed><option> |
                        PREPMSRN=<prepage roaming number><option> |
                        SMSMMSC=<SMS multisim address><option> |
                        SMSMISDN=<SMS multisim routing MSISDN><option> |
                        CNAPDB=<CNAP database address><option> |
                        OIPSMGW=<own IP-SM-GW address><option> |
                        VLRFQDN=<VLR FQDN><option>) |
                        VOLNSDM=<SMSC address for VOLTE NSDM><option> |
                        RNFOU=<routing number for foreign users><option> |
                        RNHOU=<routing number for home users><option> :
                        [NP=<numbering plan>|
                        TON=<type of number>];
                    """
                    if str(dataframe[TYPE_OF__SPECIFIC_NUMBER][index]) != 'nan' :
                        mml_command = "ZWVS:"
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[TYPE_OF__SPECIFIC_NUMBER][index],separador="=",comillas="")
                        if str(dataframe[TYPE_OF__SPECIFIC_NUMBER][index]) == 'VLRFQDN':
                            mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[DIGITS][index],separador=":",comillas="\"")
                        else:
                            mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[DIGITS][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="NP", valor=dataframe[NP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="TON", valor=dataframe[TON][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_review )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "msc_specific_number_range":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # WVC CREATE MSC NUMBER RANGE:        ZWVC:HON=3144944000&&3144944199:TON=NAT:;
            # WVJ INTERROGATE MSC NUMBER RANGE:   ZWVJ:HON:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN0114587","green"))

             # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'HANDOVER_NUMBER_-HON-',
                      'MOBILE_STATION_ROAMING_NUMBER_-MSRN-',
                      'EMERGENCY_SERVICES_ROUTING_KEY_-ESRK-',
                      'LA_BASED_HANDOVER_NUMBER_-HONLA-', 'TYPE_OF_NUMBER_-HTON-',
                      'NEW_RANGE', 'MSRN_GROUP_-RNGP-', 'ESRK_RANGE_INDEX_-EIDX-',
                      'ESRK_PREFIX_-EPRE-', 'NEW_ESRK_PREFIX_-NEPRE-',
                      'IU_SIGNALLING_CONNECTION_IDENTIFIER_-IUS-',
                      'AOIP_CALL_IDENTIFIER_-AOIP-',
                      'IDENTIFY_IP_MULTIMEDIA_ROAMING_NUMBER_RANGE_-IMRN-', 'IMRNGP',
                      'IDENTITY_GROUP_CALL_NUMBER_RANGE_-GCN-', 'TYPE_OF_NUMBER_-TON-' ]

            # Asignacion de parametros
            ACTION = llaves[1]
            HON = llaves[2]
            MSRN = llaves[3]
            ESRK = llaves[4]
            HONLA = llaves[5]
            HTON = llaves[6]
            NEW_RANGE= llaves[7]
            RNGP = llaves[8]
            EIDX = llaves[9]
            EPRE = llaves[10]
            NEPRE = llaves[11]
            IUS = llaves[12]
            AOIP = llaves[13]
            IMRN = llaves[14]
            IMRNGP= llaves[15]
            GCN = llaves[16]
            TON = llaves[17]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_review = []

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    if str(dataframe[ACTION][index]) == accion :

                        # WVJ INTERROGATE MSC NUMBER RANGE:
                        # ZWVJ:HON:;
                        """
                            WVJ:[HON |
                            MSRN |
                            ESRK <option> |
                            HONLA <option> |
                            IUS <option> ]
                            AOIP <option> ]
                            [<all> def]];
                        """
                        if str(dataframe[HON][index]) != "nan":
                            mml_command_activate = "ZWVJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor="HON",separador=";",comillas="")
                            mml_review.append(mml_command_activate)
                            cont+=1
                        if str(dataframe[MSRN][index]) != "nan":
                            mml_command_activate = "ZWVJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor="MSRN",separador=";",comillas="")
                            mml_review.append(mml_command_activate)
                            cont+=1
                        if str(dataframe[ESRK][index]) != "nan":
                            mml_command_activate = "ZWVJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor="ESRK",separador=";",comillas="")
                            mml_review.append(mml_command_activate)
                            cont+=1
                        if str(dataframe[HONLA][index]) != "nan":
                            mml_command_activate = "ZWVJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor="HONLA",separador=";",comillas="")
                            mml_review.append(mml_command_activate)
                            cont+=1
                        if str(dataframe[AOIP][index]) != "nan":
                            mml_command_activate = "ZWVJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor="AOIP",separador=";",comillas="")
                            mml_review.append(mml_command_activate)
                            cont+=1

                        # WVC CREATE MSC NUMBER RANGE:
                        # ZWVC:HON=3144944000&&3144944199:TON=NAT:;
                        """
                            WVC:(HON=<handover number>...|
                            MSRN=<mobile station roaming number>...|
                            ESRK=<emergency services routing key> <option>...|
                            HONLA=<LA based handover number> <option>...) |
                            IUS=<Iu signalling connection identifier> <option>...) |
                            AOIP=<AoIP call identifier> <option>...):
                            [TON=<type of number> |
                            [RNGP=<MSRN group> | 0 def] |
                            EIDX=<ESRK range index> <option> |
                            EPRE=<ESRK prefix> <option>];
                        """
                        if str(dataframe[ACTION][index]) != "nan":
                            mml_command = "ZWVC:"
                            mml_command = Core.formar_mml(mml_command,parametro="HON",valor= dataframe[HON][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="MSRN", valor=dataframe[MSRN][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="ESRK", valor=dataframe[ESRK][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="HONLA", valor=dataframe[HONLA][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="IUS", valor=dataframe[IUS][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="AOIP", valor=dataframe[AOIP][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="TON", valor=dataframe[TON][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="RNGP", valor=dataframe[RNGP][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="EIDX", valor=dataframe[EIDX][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="EPRE", valor=dataframe[EPRE][index],separador=";",comillas="")
                            mml.append(mml_command)
                            cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_review )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "network_and_ne_specific_numbers":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # WWS SET NETWORK OR NETWORK ELEMENT SPECIFIC NUMBER:           ZWWS:CC=57:NP=E164:;
            # WWI INTERROGATE NETWORK OR NETWORK ELEMENT SPECIFIC NUMBER:   ZWWI:ALL;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN99581494","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'TYPE_OF_SPECIFIC_NUMBER', 'DIGITS',
                      'NUMBERING_PLAN', 'TYPE_OF_PREFIX',
                      'PERCENTAGE_RATE_ON_REMNANT_TRAFFIC_DISTRIBUTION']

            # Asignacion de parametros
            TYPE_OF_SPECIFIC_NUMBER= llaves[2]
            DIGITS= llaves[3]
            NUMBERING_PLAN= llaves[4]
            TYPE_OF_PREFIX= llaves[5]
            PERCENTAGE_RATE_ON_REMNANT_TRAFFIC_DISTRIBUTION= llaves[6]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_review = []

                # Cabecera de comando MML de creacion / actualizacion / borrado segun corresponda

                mml_command_activate = "ZWWI:ALL;"
                mml_review.append(mml_command_activate)

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # WWS SET NETWORK OR NETWORK ELEMENT SPECIFIC NUMBER:
                    # ZWWS:CC=57:NP=E164:;
                    """
                        WWS: ( CC = <own country code> |
                        IPRE = <international prefix> |
                        NPRE = <national prefix> |
                        NDC = <national destination code> |
                        CAC = <national carrier access code> <option> ):
                        [ NP = <numbering plan> |
                        TYPE = <type of prefix> <option> ]... ;
                    """
                    if str(dataframe[TYPE_OF_SPECIFIC_NUMBER][index]) != 'nan' :
                        mml_command = "ZWWS:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TYPE_OF_SPECIFIC_NUMBER][index],separador="=",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[DIGITS][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP", valor=dataframe[NUMBERING_PLAN][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TYPE_OF_PREFIX][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_review )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "plmn_parameters_msc_or_vlr":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              MX - VLR and PLMN Parameter Handling
            # MXP OUTPUT PLMN PARAMETERS   :   ZMXP:NAME=SETAR_ARUBA;
            # MXA ADD PLMN    :   ZMXA:NAME=SETAR_ARUBA:;
            # MXN MODIFY PLMN PARAMETERS   :   ZMXN:NAME=SETAR_ARUBA:SLOC=Y,SPER=N,SMOC=N,SMTC=N,SMOS=N,SMTS=N,SMTU=N,SMTL=Y,SSSO=N,SIMSI=Y,INEW=Y,IIMSI=Y,ILOC=1,IPER=0,IMOC=0,IMTC=0,IMOS=0,IMTS=0,IMTU=0,IMTL=0,ISSO=0,BLE=BLK,GLE=TR,UIE=AL,:::::::::::::::;
            #                                  ZMXN:NAME=SETAR_ARUBA::TNEW=Y,TIMSI=Y,TLOC=1,TPER=1,TMOC=0,TMOS=0,TMTC=0,TMTS=0,TMTU=0,TMTL=0,TSSO=0,:ANEW=Y,AIMSI=Y,ALOC=1,APER=0,AMOC=0,AMOS=0,AMTC=0,AMTS=0,AMTU=0,AMTL=0,ASSO=0,:E1=0,E2=0,E3=0,E4=0,E7=0,::::::::::::;
            #                                  ZMXN:IND=162::::::CAMEL=2;
            #                                  ZMXN:NAME=SETAR_ARUBA:::::NOCIPH=Y,A51=Y,A53=N,A54=N,:HPLMN=N,HCOUN=N,TRPU=Y,CIPH=Y,MSRN=30,RNGP="                  00",CCLEN=3,PNS=20,SKEY=N,TERM=O,CAMEL=2,REGR=N,ZCHLR=Y,FRAUD=Y,UCIPH=Y,::::::;
            #                                  ZMXN:NAME=SETAR_ARUBA::::::EMLPPDP=4,TRACE=Y,MOLR=Y,MTLR=Y,DEFMTLR=Y,SEMLPP=Y,UDLRC=ROAM,:::UNOCIPH=N,UEA1=Y,:UIA1=Y,:GTOG=Y,GTOU=Y,UTOG=Y,UTOU=Y,USSDTYP=,:::::;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986304","green"))

            llaves = [ 'Unnamed: 2', 'Unnamed: 3',
                      'LOCATION_UPDATE_-SLOC-', 'PERIODIC_LOCATION_UPDATE_-SPER-', 'MOBILE_ORIGINATING_CALL_-SMOC-',  'MOBILE_TERMINATING_CALL_-SMTC-',
                      'MOBILE_ORIGINATING_SMS_-SMOS-', 'MOBILE_TERMINATING_SMS_-SMTS-', 'MOBILE_TERMINATING_USSD_-SMTU-', 'MOBILE_TERMINATING_LOCATION_REQUEST_-SMTL-',
                      'MOBILE_SS_OPERATION_-SSSO-', 'IMSI_ATTACH_-SIMSI-', 'LOCATION_UPDATE_NEW_VISITOR_-INEW-', 'IMSI_ATTACH_-IIMSI-',

                      'LOCATION_UPDATE_-ILOC-', 'PERIODIC_LOCATION_UPDATE_-IPER-', 'MOBILE_ORIGINATING_CALL_-IMOC-', 'MOBILE_TERMINATING_CALL_-IMTC-',
                      'MOBILE_ORIGINATING_SMS_-IMOS-', 'MOBILE_TERMINATING_SMS_-IMTS-', 'MOBILE_TERMINATING_USSD_-IMTU-', 'MOBILE_TERMINATING_LOCATION_REQUEST_-IMTL-',
                      'MOBILE_SS_OPERATION_-ISSO-', 'ON_A_CS_FALLBACK_OPERATION_-ICSFB-',

                      'BLACK_LIST_EFFECT_-BLE-', 'GRAY_LIST_EFFECT_-GLE-', 'EFFECT_OF_AN_UNKNOWN_IMEI_-UIE-',

                      'LOCATION_UPDATE_NEW_VISITOR_-TNEW-', 'IMSI_ATTACH_-TIMSI-', 'LOCATION_UPDATE_-TLOC-', 'PERIODIC_LOCATION_UPDATE_-TPER-',
                      'MOBILE_ORIGINATING_CALL_-TMOC-', 'MOBILE_ORIGINATING_SMS_-TMOS-', 'MOBILE_TERMINATING_CALL_-TMTC-', 'MOBILE_TERMINATING_SMS_-TMTS-',
                      'MOBILE_TERMINATING_USSD_-TMTU-', 'MOBILE_TERMINATING_LOCATION_REQUEST_-TMTL-', 'MOBILE_SS_OPERATION_-TSSO-', 'ON_A_CS_FALLBACK_OPERATION_-TCSFB-',

                      'LOCATION_UPDATE_NEW_VISITOR_-ANEW-', 'IMSI_ATTACH_-AIMSI-',

                      'LOCATION_UPDATE_-ALOC-', 'PERIODIC_LOCATION_UPDATE_-APER-', 'MOBILE_ORIGINATING_CALL_-AMOC-', 'MOBILE_ORIGINATING_SMS_-AMOS-',
                      'MOBILE_TERMINATING_CALL_-AMTC-', 'MOBILE_TERMINATING_SMS_-AMTS-', 'MOBILE_TERMINATING_USSD_-AMTU-', 'MOBILE_TERMINATING_LOCATION_REQUEST_-AMTL-',
                      'MOBILE_SS_OPERATION_-ASSO-', 'ON_AN_IMSI_ATTACH_-AIACC-', 'ON_A_CS_FALLBACK_OPERATION_-ACSFB-',

                      'UNITS_PER_INTERVAL_-E1-', 'SECONDS_PER_INTERVAL_-E2-', 'SCALING_FACTOR_-E3-', 'UNIT_INCREMENT_-E4-', 'INITIAL_SECONDS_PER_TIME_INTERVAL_-E7-',

                      'ALLOW_NO_CIPHERED_CONNECTION_-NOCIPH-', 'ALLOW_A5-1_CIPHERING_-A51-', 'ALLOW_A5-3_CIPHERING_-A53-', 'ALLOW_A5-4_CIPHERING_-A54-',

                      'EIR_ADDRESS_-EIR-', 'HOME_VS_VISITOR_PLMN_-HPLMN-', 'HOME_VS_FOREIGN_COUNTRY_-HCOUN-', 'TRIPLET_REUSE_-TRPU-', 'CIPHERING_USAGE_-CIPH-',
                      'MSRN_LIFE_TIME_-MSRN-', 'MSRN_GROUP_-RNGP-', 'COUNTRY_CODE_LENGHT_-CCLEN-', 'PNS_TIME_LIMIT_-PNS-', 'NEW_PLMN_NAME_-NAME-', 'SCP_ADDRESS_-SCP-',
                      'SERVICE_KEY_-SKEY-', 'GSMS_SCP_ADDRESS_-SSCP-', 'SMS_SERVICE_KEY_-SSKEY-', 'GENERAL_PARAMETER_-_TRAFIFIC_TERMINATION_ON_CANCEL_LOCATION_-TERM-',
                      'SUPPORTED_CAMEL_PHASE_-CAMEL-',  'ALLOW_REGIONAL_ROAMING_-REGR-', 'ZONE_CODES_-ZC-', 'ZONE_CODES_FROM_HLR_-ZCHLR-', 'ALLOW_FRAUD_HANDLING_-FRAUD-',
                      'INTER-PLMN_HANDOVER_AGREEMENT_LIST_-HOAGRE-', 'UMTS_CIPHERING_-UCIPH-', 'EQUIVALENT_PLMNS_-EQPLMNS-', 'EQUIVALENT_PLMNS_-EQPLMN-',
                      'PSI_PAGING_ALLOWED_-PSI-', 'EMLPP_DEFAULT_PRIORITY_-EMLPPDP-', 'TRACE_ACTIVATION_PARAMETER_-TRACE-', 'MOBILE_ORIGINATED_LOCATION_REQUEST_PARAMETER_-MOLR-',
                      'MOBILE_TERMINATED_LOCATION_REQUEST_PARAMETER_-MTLR-', 'DEFERRED_MOBILE_TERMINATED_LOCATION_REQUEST_PARAMETER_-DEFMTLR-', 'ALLOW_SUPPORT_OF_EMLPP_-SEMLPP-',
                      'EXACT_MOBILE_STATION_CATEGORY_-EXMSCAT-', 'SUPPORT_OF_BASIC_OPTIMAL_ROUTING_-SBOR-', 'PLMN_SPECIFIC_TRIGGERSM_GENERATION_-TRIGNTMS-',
                      'REJECT_CAUSE_FOR_UPDATE_LOCATION_REJECTION_-UDLRC-',

                      'NITZ_PARAMETER_-_FULL_NETWORK_NAME_-FLNAME-', 'NITZ__PARAMETER_-_SHORT_NETWORK_NAME_-SHNAME-', 'NITZ_PARAMETER_-_ADD_COUNTRY_INITIALS_TO_FULL_NETWORK_NAME_-ADDCIFN-',
                      'NITZ__PARAMETER_-_ADD_COUNTRY_INITIALS_TO_SHORT_NETWORK_NAME_-ADDCISN-',

                      'UMTS_NONCIPHERED_CONNECTION_-UNOCIPH-', 'UEA1',

                      'UIA1',

                      'GSM_SUB_TO_GSM_NET_-GTOG-', 'GSM_SUB_TO_UMTS_NET_-GTOU-', 'UMTS_SUB_TO_GSM_NET_-UTOG-', 'UMTS_SUB_TO_UMTS_NET_-UTOU-',

                      'PLMN_PARAMETER_-_F1', 'PLMN_PARAMETER_-_F2', 'PLMN_PARAMETER_-_F3', 'PLMN_PARAMETER_-_F4', 'PLMN_PARAMETER_-_F5', 'PLMN_PARAMETER_-_F6',
                      'PLMN_PARAMETER_-_F7', 'PLMN_PARAMETER_-_F8', 'PLMN_PARAMETER_-_F9', 'PLMN_PARAMETER_-_FA', 'PLMN_PARAMETER_-_FB', 'PLMN_PARAMETER_-_FC',
                      'PLMN_PARAMETER_-_FD', 'PLMN_PARAMETER_-_FE',  ]

            PLMN_NAME = llaves[0];   PLMN_INDEX = llaves[1]
            # IMEI_STATUS_CHECK
            SLOC = llaves[2];        SPER = llaves[3];        SMOC = llaves[4];        SMTC = llaves[5];        SMOS = llaves[6]
            SMTS = llaves[7];        SMTU = llaves[8];        SMTL = llaves[9];        SSSO = llaves[10];       SIMSI = llaves[11]
            INEW = llaves[12];       IIMSI = llaves[13]

            # IMEI_CHECKING_COUNTER
            ILOC = llaves[14];       IPER = llaves[15];       IMOC = llaves[16];       IMTC = llaves[17];       IMOS = llaves[18]
            IMTS = llaves[19];       IMTU = llaves[20];       IMTL = llaves[21];       ISSO = llaves[22];       ICSFB = llaves[23]

            # EFFECTS_OF_EIR_LIST
            BLE = llaves[24];        GLE = llaves[25];        UIE = llaves[26]

            # TMSI_ALLOCATION
            TNEW= llaves[27];       TIMSI= llaves[28];        TLOC= llaves[29];        TPER= llaves[30];        TMOC= llaves[31]
            TMOS= llaves[32];       TMTC= llaves[33];         TMTS= llaves[34];        TMTU= llaves[35];        TMTL= llaves[36]
            TSSO= llaves[37];       TCSFB= llaves[38]

            # AUTHENTICATION
            ANEW= llaves[39];       AIMSI= llaves[40]

            # AUTHENTICATION_COUNTER
            ALOC = llaves[41];      APER = llaves[42];        AMOC = llaves[43];       AMOS = llaves[44];       AMTC = llaves[45]
            AMTS = llaves[46];      AMTU = llaves[47];        AMTL = llaves[48];       ASSO = llaves[49];       AIACC = llaves[50]
            ACSFB = llaves[51]

            # ADVICE_OF_CHARGE
            E1 = llaves[52];       E2 = llaves[53];          E3 = llaves[54];          E4 = llaves[55];         E7 = llaves[56]

            # A5_ALGORITHM
            NOCIPH = llaves[57];   A51 = llaves[58];         A53 = llaves[59];         A54 = llaves[60]

            # GENERAL_PARAMETER
            EIR = llaves[61];         HPLMN = llaves[62];       HCOUN = llaves[63];        TRPU = llaves[64];         CIPH = llaves[65]
            MSRN = llaves[66];        RNGP = llaves[67];        CCLEN = llaves[68];        PNS = llaves[69];          NEW_PLMN_NAME = llaves[70]
            SCP = llaves[71];         SKEY = llaves[72];        SSCP = llaves[73];         SSKEY = llaves[74];        TERM = llaves[75]
            CAMEL = llaves[76];       REGR = llaves[77];        ZC = llaves[78];           ZCHLR = llaves[79];        FRAUD = llaves[80]
            HOAGRE = llaves[81];      UCIPH = llaves[82];       EQPLMNS = llaves[83];      EQPLMN = llaves[84];       PSI = llaves[85]


            EMLPPDP = llaves[86];     TRACE = llaves[87];       MOLR = llaves[88];         MTLR = llaves[89];         DEFMTLR = llaves[90]
            SEMLPP = llaves[91];      EXMSCAT = llaves[92];     SBOR = llaves[93];         TRIGNTMS = llaves[94];     UDLRC = llaves[95]

            # NITZ_PARAMETER
            FLNAME = llaves[96];      SHNAME = llaves[97];      ADDCIFN = llaves[98];      ADDCISN = llaves[99]

            # UMTS_ENCRYPTION_ALGORITHM
            UNOCIPH = llaves[100];    UEA1 = llaves[101]

            # UMTS_INTEGRITY_ALGORITHM
            UIA1 = llaves[102]

            # NETWORK_ACCESS_RIGHT
            GTOG = llaves[103];       GTOU = llaves[104];       UTOG = llaves[105];        UTOU = llaves[106]

            # PLMN_PARAMETER
            F1 = llaves[107];         F2 = llaves[108];         F3 = llaves[109];          F4 = llaves[110];          F5 = llaves[111]
            F6 = llaves[112];         F7 = llaves[113];         F8 = llaves[114];          F9 = llaves[115];          FA = llaves[116]
            FB = llaves[117];         FC = llaves[118];         FD = llaves[119];          FE = llaves[120]



            if accion == "CREATE":
                mml = []
                mml_activate = []
                spc = ""

                cont=0
                for index, row in dataframe.iterrows():
                    cont+=1

                    # ZMXP:NAME=SETAR_ARUBA;
                    """
                        MXP: ( NAME = <PLMN name> | IND = <PLMN index> ) ;
                    """
                    if str(dataframe[PLMN_NAME][index]) != 'nan' :
                        mml_command_activate = "ZMXP:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="IND",valor=dataframe[PLMN_INDEX][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)

                    # ZMXA:NAME=SETAR_ARUBA:;
                    """
                        MXA: NAME = <PLMN name>;
                    """
                    if str( dataframe[PLMN_NAME][index] ) != 'nan' :
                        mml_command = "ZMXA:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=";", comillas="")
                        mml.append(mml_command)

                    # name 1, name2, name3, name 4
                    #  ZMXN:NAME=SETAR_ARUBA:SLOC=Y,SPER=N,SMOC=N,SMTC=N,SMOS=N,SMTS=N,SMTU=N,SMTL=Y,SSSO=N,SIMSI=Y,INEW=Y,IIMSI=Y,ILOC=1,IPER=0,IMOC=0,IMTC=0,IMOS=0,IMTS=0,IMTU=0,IMTL=0,ISSO=0,BLE=BLK,GLE=TR,UIE=AL,:::::::::::::::;
                    """
                        MXN: ( NAME = <PLMN name> |
                        IND = <PLMN index> ) :
                        [ [ <<name1>> = Y | N ]... ,
                        [ <<name2>> = Y | N ]... ,
                        [ <<name3>> = <number> ]... ,
                        [ <<name4>> = BLK | TR | AL ]...,
                        [ EIR = <EIR address> <option> ] ]:
                        [[ <<name5>> = Y | N ]... ,
                        [ <<name6>> = <number> ]... ]:
                        [[ <<name7>> = Y | N ]... ,
                        [ <<name8>> = <number> ]... ]:
                        [[ <<name9>> = <number> ]...] :
                        [[ <<name10>> = Y | N ]...] :
                        [ [ HPLMN = <home vs. visitor PLMN> ] |
                        [ HCOUN = <home vs. foreign country> ] |
                        [ TRPU = <triplet use> ] |
                        [ CIPH = <ciphering usage> ] |
                        MSRN = <MSRN life time> |
                        RNGP = <MSRN group> |
                        CCLEN = <country code length> |
                        PNS = <PNS time limit> <option> |
                        NAME = <PLMN name> |
                        SCP = <SCP address> <option> |
                        SKEY = <service key> <option> |
                        SINMM = <special auto IN-MM Y | N> <option> |
                        SSCP = <SCP address> <option> |
                        SSKEY = <service key> <option> |
                        TERM = <traffic termination on cancel location> <option> |
                        CAMEL = <supported CAMEL phase> <option> |
                        REGR = <allow regional roaming> <option> |
                        ZC = <zone codes> <option> |
                        [ ZCHLR = <zone codes from HLR> <option> ] |
                        FRAUD = <allow fraud handling> <option>
                        HOAGRE = <inter—PLMN handover agreements <option> |
                        EQPLMNS = <equivalent PLMNs list> <option> |
                        EQPLMN = <quivalent PLMNs list> <option> |
                        [ UCIPH = <UMTS ciphering> ]|
                        [ PSI = <PSI paging allowed> <option>]|
                        EMLPPDP = <emlpp default priority> <option>}
                        [ TRACE = <trace activation parameter> <option> ] |
                        [ MOLR = <mobile originated location request parameter> <option> |
                        MTLR = <mobile terminated location request parameter> <option> |
                        DEFMTLR = <deferred mobile terminated location request parameter> <option> ] |
                        [ SEMLPP = <allow support of eMLPP> <option> ] |
                        [ EXMSCAT = <EXMSCAT> <option> ] |
                        [ SBOR = Y | N ] |
                        [ TRIGNTMS = <PLMN specific TriggerSM generation> <option>] |
                        [ UDLRC = <PLMN specific reject cause for update location rejection>
                        <option>] |
                        [ SS253 = USSDB | N ] |
                        [ LAIN = Y | N |
                        ZCDP1 = ALL | NONE | <zone code> |
                        ZCDP2ZONE = ALL | NONE | <zone code> |
                        ZCDP3IMSIA = ALL | NONE | <zone code> |
                        ZCDP3PER = ALL | NONE | <zone code> |
                        ZCDP3INTRA = ALL | NONE | <zone code> ]
                        [ CSPSCO = Y | N <option> ] |
                        [ PREP = Y | N | DEPENDS <option> ] |
                        [ ICLIR = Y | N <option> ] |
                        [ LFTN = Y | N <option> ] |
                        [ CNAP = Y | N <option> ] |
                        [ ARBS30 = Y | N <option> ] |
                        [ RSUBT = Y | N <option> ] |
                        [ ALW3GHO = Y | N <option> ] |
                        [ ALW2GHO = Y | N <option> ] |
                        [ MTRF = Y | N <option> ] |
                        [ RUNVA = ATI | SFL | N <option>]
                        [ DPIC = <default preferred interexchange carrier> <option> |
                        DPLOCK = <dpic lock> <option> |
                        PICREL = <pic and dpic relation> <option> |
                        PLOCKREL = <pic lock and dpic lock relation> <option> ]|
                        [ NOVINA = <number of fetched vectors if none available>] <option> |
                        [ ATIDLY = <any time interrogation delay time, upon CSFB to other MSS >] <option
                        > |
                        [ FLNAME = <full network name> <option> |
                        SHNAME = <short network name> <option> |
                        ADDCIFN = <add country initials to full network name> <option> |
                        ADDCISN = <add country initials to short network name> <option> ]... :
                        [ [ UNOCIPH = Y | N <option>],
                        [ UEA1 = Y | N <option>],
                        [ UEA2 = Y | N <option>],
                        [ UEA3 = Y | N <option>],
                        [ UEA4 = Y | N <option>],
                        [ UEA5 = Y | N <option>],
                        [ UEA6 = Y | N <option>],
                        [ UEA7 = Y | N <option>],
                        [ UEA8 = Y | N <option>],
                        [ UEA9 = Y | N <option>],
                        [ UEA10 = Y | N <option>],
                        [ UEA11 = Y | N <option>],
                        [ UEA12 = Y | N <option>],
                        [ UEA13 = Y | N <option>],
                        [ UEA14 = Y | N <option>],
                        [ UEA15 = Y | N <option>] ] :
                        [ [ UIA1 = Y | N <option>],
                        [ UIA2 = Y | N <option>],
                        [ UIA3 = Y | N <option>],
                        [ UIA4 = Y | N <option>],
                        [ UIA5 = Y | N <option>],
                        [ UIA6 = Y | N <option>],
                        [ UIA7 = Y | N <option>],
                        [ UIA8 = Y | N <option>],
                        [ UIA9 = Y | N <option>],
                        [ UIA10 = Y | N <option>],
                        [ UIA11 = Y | N <option>],
                        [ UIA12 = Y | N <option>],
                        [ UIA13 = Y | N <option>],
                        [ UIA14 = Y | N <option>],
                        [ UIA15 = Y | N <option>] ] :
                        [ [ GTOG = Y | N <option> ] ,
                        [ GTOU = Y | N <option> ] ,
                        [ UTOG = Y | N <option> ] ,
                        [ UTOU = Y | N <option> ] ,
                        [ RCGTOG = LA | PLMN | ROAM | CELL | NO <option> ] ,
                        [ RCGTOU = LA | PLMN | ROAM | CELL | NO <option> ] ,
                        [ RCUTOG = LA | PLMN | ROAM | CELL | NO <option> ] ,
                        [ RCUTOU = LA | PLMN | ROAM | CELL | NO <option> ] ,
                        [ USSDWHT = <ussd barring as white list> |
                        USSDBLK = <ussd barring as black list> |
                        USSDTYP = <change ussd barring type>... ] ] :
                        [ <FORCEISD> <option> ]:
                        [ UREPIN = <used reporting instances> <option> ]:
                        [ [ F1 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F2 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F3 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F4 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F5 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F6 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F7 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F8 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ F9 = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ FA = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ FB = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ FC = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ FD = HANDLE | RELAY | DECAF | ICSIND <option> ],
                        [ FE = HANDLE | RELAY | DECAF | ICSIND <option> ] ]]:
                        [ [ ICS = Y | N <option> ] ] ;
                    """
                    if str( dataframe[PLMN_NAME][index] ) != 'nan' :
                        mml_command = "ZMXN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=dataframe[PLMN_INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SLOC",valor=dataframe[SLOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPER",valor=dataframe[SPER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMOC",valor=dataframe[SMOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMTC",valor=dataframe[SMTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMOS",valor=dataframe[SMOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMTS",valor=dataframe[SMTS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMTU",valor=dataframe[SMTU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMTL",valor=dataframe[SMTL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSSO",valor=dataframe[SSSO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SIMSI",valor=dataframe[SIMSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INEW",valor=dataframe[INEW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IIMSI",valor=dataframe[IIMSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ILOC",valor=dataframe[ILOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPER",valor=dataframe[IPER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMOC",valor=dataframe[IMOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMTC",valor=dataframe[IMTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMOS",valor=dataframe[IMOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMTS",valor=dataframe[IMTS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMTU",valor=dataframe[IMTU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMTL",valor=dataframe[IMTL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ISSO",valor=dataframe[ISSO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ICSFB",valor=dataframe[ICSFB][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BLE",valor=dataframe[BLE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GLE",valor=dataframe[GLE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UIE",valor=dataframe[UIE][index],separador=":::::::;", comillas="")
                        mml.append(mml_command)

                    # name5, name6 :name7, name8:name9
                    # ZMXN:NAME=HPLMN_EAST::TNEW=Y,TIMSI=Y,TLOC=1,TPER=1,TMOC=0,TMOS=0,TMTC=0,TMTS=0,TMTU=0,TMTL=0,TSSO=0,:ANEW=Y,AIMSI=Y,ALOC=0,APER=0,AMOC=10,AMOS=0,AMTC=10,AMTS=0,AMTU=0,AMTL=0,ASSO=0,:E1=0,E2=0,E3=0,E4=0,E7=0,::::::::::::;
                    if str( dataframe[PLMN_NAME][index] ) != 'nan' :
                        mml_command = "ZMXN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=dataframe[PLMN_INDEX][index],separador="::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TNEW",valor=dataframe[TNEW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIMSI",valor=dataframe[TIMSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TLOC",valor=dataframe[TLOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TPER",valor=dataframe[TPER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMOC",valor=dataframe[TMOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMOS",valor=dataframe[TMOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMTC",valor=dataframe[TMTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMTS",valor=dataframe[TMTS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMTU",valor=dataframe[TMTU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TMTL",valor=dataframe[TMTL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TSSO",valor=dataframe[TSSO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TCSFB",valor=dataframe[TCSFB][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANEW",valor=dataframe[ANEW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AIMSI",valor=dataframe[AIMSI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALOC",valor=dataframe[ALOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="APER",valor=dataframe[APER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMOC",valor=dataframe[AMOC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMOS",valor=dataframe[AMOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMTC",valor=dataframe[AMTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMTS",valor=dataframe[AMTS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMTU",valor=dataframe[AMTU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMTL",valor=dataframe[AMTL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASSO",valor=dataframe[ASSO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AIACC",valor=dataframe[AIACC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACSFB",valor=dataframe[ACSFB][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="E1",valor=dataframe[E1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="E2",valor=dataframe[E2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="E3",valor=dataframe[E3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="E4",valor=dataframe[E4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="E7",valor=dataframe[E7][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOCIPH",valor=dataframe[NOCIPH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="A51",valor=dataframe[A51][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="A53",valor=dataframe[A53][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="A54",valor=dataframe[A54][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EIR",valor=dataframe[EIR][index],separador="::::::::::;", comillas="")
                        mml.append(mml_command)

                    # name10:HPLMN=,....
                    # ZMXN:NAME=SETAR_ARUBA:::::NOCIPH=Y,A51=Y,A53=N,A54=N,:HPLMN=N,HCOUN=N,TRPU=Y,CIPH=Y,MSRN=30,RNGP="                  00",CCLEN=3,PNS=20,SKEY=N,TERM=O,CAMEL=2,REGR=N,ZCHLR=Y,FRAUD=Y,UCIPH=Y,::::::;
                    if str( dataframe[PLMN_NAME][index] ) != 'nan' :
                        mml_command = "ZMXN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=dataframe[PLMN_INDEX][index],separador="::::::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HPLMN",valor=dataframe[HPLMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HCOUN",valor=dataframe[HCOUN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRPU",valor=dataframe[TRPU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CIPH",valor=dataframe[CIPH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MSRN",valor=dataframe[MSRN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNGP",valor=dataframe[RNGP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CCLEN",valor=dataframe[CCLEN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PNS",valor=dataframe[PNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NEW_PLMN_NAME",valor=dataframe[NEW_PLMN_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCP",valor=dataframe[SCP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SKEY",valor=dataframe[SKEY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSCP",valor=dataframe[SSCP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSKEY",valor=dataframe[SSKEY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TERM",valor=dataframe[TERM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CAMEL",valor=dataframe[CAMEL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REGR",valor=dataframe[REGR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ZC",valor=dataframe[ZC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ZCHLR",valor=dataframe[ZCHLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FRAUD",valor=dataframe[FRAUD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HOAGRE",valor=dataframe[HOAGRE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UCIPH",valor=dataframe[UCIPH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EQPLMNS",valor=dataframe[EQPLMNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EQPLMN",valor=dataframe[EQPLMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PSI",valor=dataframe[PSI][index],separador=":::::::;", comillas="")
                        mml.append(mml_command)

                    # ZMXN:NAME=HPLMN_EAST::::::EMLPPDP=4,TRACE=Y,MOLR=Y,MTLR=Y,DEFMTLR=Y,SEMLPP=Y,UDLRC=ROAM,:::UNOCIPH=N,UEA1=Y,:UIA1=Y,:GTOG=Y,GTOU=Y,UTOG=Y,UTOU=Y,USSDTYP=,:::::;
                    if str( dataframe[PLMN_NAME][index] ) != 'nan' :
                        mml_command = "ZMXN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PLMN_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=dataframe[PLMN_INDEX][index],separador="::::::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EMLPPDP",valor=dataframe[EMLPPDP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRACE",valor=dataframe[TRACE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MOLR",valor=dataframe[MOLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MTLR",valor=dataframe[MTLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFMTLR",valor=dataframe[DEFMTLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SEMLPP",valor=dataframe[SEMLPP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EXMSCAT",valor=dataframe[EXMSCAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TSBORRPU",valor=dataframe[SBOR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRIGNTMS",valor=dataframe[TRIGNTMS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UDLRC",valor=dataframe[UDLRC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FLNAME",valor=dataframe[FLNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SHNAME",valor=dataframe[SHNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDCIFN",valor=dataframe[ADDCIFN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDCISN",valor=dataframe[ADDCISN][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UNOCIPH",valor=dataframe[UNOCIPH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUEA1KEY",valor=dataframe[UEA1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UIA1",valor=dataframe[UIA1][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTOG",valor=dataframe[GTOG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTOU",valor=dataframe[GTOU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UTOG",valor=dataframe[UTOG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UTOU",valor=dataframe[UTOU][index],separador=":::::::;", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UTOU",valor=dataframe[UTOU][index],separador=":::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F1",valor=dataframe[F1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F2",valor=dataframe[F2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F3",valor=dataframe[F3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F4",valor=dataframe[F4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F5",valor=dataframe[F5][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F6",valor=dataframe[F6][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F7",valor=dataframe[F7][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F8",valor=dataframe[F8][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="F9",valor=dataframe[F9][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FA",valor=dataframe[FA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FB",valor=dataframe[FB][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FC",valor=dataframe[FC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FD",valor=dataframe[FD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FE",valor=dataframe[FE][index],separador=":;", comillas="")
                        mml.append(mml_command)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont


        if hoja == "vlr_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # MXM MODIFY VLR PARAMETERS:
            # MXO OUTPUT VLR PARAMETERS:
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986304","green"))

            print(colored("EN CONSTRUCCION","red"))

            # llaves de la hoja:
            llaves = [ ]
            cont = 0

            mml = []
            mml_activate = []

            """

            "VLR_CLEANING_START_TIME_-CTIM-",
            "MINIMUM_NUMBER_OF_TRIPLETS_KEPT_ON_RECORD_-MINT-",
            "IMPLICIT_IMSI_DETACH_TIME_LIMIT_-IMPLTI-",
            "CALL_WAITING_-CWTIME-",
            "LOITERING_-LOITER-",
            "USE_OF_CCBS_WHEN_UDUB_-CCBSUDUB-",
            "USE_OF_CCBS_WHEN_CFB_-CCBSCFB-",
            "MINIMUM_NUMBER_OF_QUINTETS_KEPT_ON_RECORD_-MINQ-",
            "PRIORITY_MODE_CPU_LOAD_LEVEL_-PRIMO-",
            "MOC_PRIORITY_-MOCPRI-",
            "MTC_PRIORITY_-MTCPRI-",
            "MO_SM_PRIORITY_-SMOPRI-",
            "MT_SM_PRIORITY_-SMTPRI-",
            "INTRA_VLR_LU_PRIORITY_-INTALU-",
            "INTER_VLR_LU_PRIORITY_-INTELU-",

            "TMSI_USAGE_-TMUSE-"	"AUTHENTICATION_USAGE_-AUTH-"	AUTHENTICATION_RETRY_USAGE_-RAUT-	TMSI_AUTHENTICATION_RETRY_USAGE_-TRAUT-	IMPLICIT_IMSI_DETACH_USAGE_-IMPLIC-	AUTHENTICATIONS_WITH_EMERGENCY_CALLS_-AOEC-	IMEI_CHECKING_WITH_EMERGENCY_CALLS_-ICOEC-	ALLOW_LOCATION_UPDATE_WHILE_SCP_UNAVAILABLE_-MMSCP-	ALLOW_GAPPING_IN_IN-MM_-MMGAP-	ALLOW_SHORT_MESSAGE_TRANSFER_WHILE_SCP_UNAVAILABLE_-SMSSCP-	ALLOW_GAPPING_IN_IN-SMS_-SMSGAP-	NUMBER_OF_SIMULTANIOUS_CALL_TRANSFERS_ALLOWED_-SCT-	ALLOW_CALL_TRANSFER_WHEN_MAX_EXCEEDED_-SCTACT-	TRAFFIC_TERMINATION_ON_TERMINATION_REQUEST_-TERM-	DEFAULT_ACTION_FOR_CT_INVOCATIONS_-ACTCTI-
FORCE_AUTHENTICATION_IF_SGS_PAGE_RESPONSE_IS_FROM_OTHER_LA_-ADIFFLA-

LINE_IDENTIFICATION_-_CALLING_LINE_IDENTIFICATION_PRESENTATION_-CLIP-	LINE_IDENTIFICATION_-_CALLING_LINE_IDENTIFICATION_RESTRICTION_-CLIR-	LINE_IDENTIFICATION_-_CONNECTED_LINE_IDENTIFICATION_PRESENTATION_-COLP-	WIDEBAND_AMR_SUBSCRIPTION_IN_THE_MSS_-AMRWBSUB-_	LINE_IDENTIFICATION_-_CONNECTED_LINE_IDENTIFICATION_RESTRICTION_-COLR-	CALL_FORWARDING_-_CALL_FORWARDING_UNCONDITIONAL_-CFU-	CALL_FORWARDING_-_CALL_FORWARDING_ON_BUSY_-CFB-	CALL_FORWARDING_-_CALL_FORWARDING_ON_NO_ANSWER_-CFNA-	CALL_FORWARDING_-_CALL_FORWARDING_ON_NOT_REACHABLE_-CFNR-	CALL_FORWARDING_-_DEFAULT_CALL_FORWARDING_-DCF-	LONG_FORWARDED-TO_NUMBER_SUPPORTED_-LFTN-	CALL_OFFERING_-_CALL_DEFLECTION_-CD-	CALL_OFFERING_-_CALL_TRANSFER_-CT-	CALL_COMPLETION_-_CALL_WAITING_-CW-	CALL_COMPLETION_-_CALL_HOLD_-HOLD-	CALL_COMPLETION_-_COMPLETION_OF_CALLS_TO_BUSY_SUBSCRIBERS_-CCBS-	MULTIPARTY_-_MULTIPARTY_-MPTY-	COMMUNITY_OF_INTEREST_-_CLOSED_USER_GROUP_-CUG-	CHARGING_-_ADVICE_OF_CHARGE_INFORMATION_-AOCI-	CHARGING_-_ADVICE_OF_CHARGE_CHARGING_-AOCC-	CALL_RESTRICTION_-_BARRING_OF_ALL_OUTGOING_CALLS_-BAOC-	CALL_RESTRICTION_-_BARRING_OF_ALL_OUTGOING_INTERNATIONAL_CALLS_-BOIC-	CALL_RESTRICTION_-_BARRING_OF_ALL_OUTGOING_INTERNATIONAL_NON-HPLMN_CALLS_-BOIH-	NOKIA_SPECIFIC_SERVICE_-_CALL_TRANSFER_RECALL_-CTR-	NOKIA_SPECIFIC_SERVICE_-_INTELLIGENT_NETWORK_CATEGORY_KEY_-ICK-	NOKIA_SPECIFIC_SERVICE_-_SERVICE_SET_INDEX_-SSET-	NOKIA_SPECIFIC_SERVICE_-_CHARGING_AREA_-CA-	NOKIA_SPECIFIC_SERVICE_-_HOT_BILLING_-HB-	NOKIA_SPECIFIC_SERVICE_-_PRIVATE_NUMBERING_INDEX_-PNI-	NOKIA_SPECIFIC_SERVICE_-_REDIRECTION_DESTINATION_INDEX_-RDI-	ADDITIONAL_INFORMATION_TRANSFER_-USER-TO-USER_SIGNALLING_SERVICE-_-_CALL_ORIGINATION_-UUS1-	ADDITIONAL_INFORMATION_TRANSFER_-USER-TO-USER_SIGNALLING_SERVICE-_-_REMOTE_PHONE_ALERTING_-UUS2-	ADDITIONAL_INFORMATION_TRANSFER_-USER-TO-USER_SIGNALLING_SERVICE-_-_CONNECTION_ESTABLISHMENT_-UUS3-	ENHANCED_MULTI-LEVEL_PRECED_-_ENHANCED_MULTI-LEVEL_PRECEDENCE_AND_PRE-EMPTION_-EMLPP-	SPEECH_TRANSMISSION_-_TELEPHONY_-T11-	SPEECH_TRANSMISSION_-_ALTERNATE_LINE_SERVICE_-TD1-	SHORT_MESSAGE_-_SHORT_MESSAGE_MOBILE_TERMINATED_-T21-	SHORT_MESSAGE_-_SHORT_MESSAGE_MOBILE_ORIGINATED_-T22-	FACSIMILE_TRANSMISSION_-_FAX_GR3_AND_ALTERNATE_SPEECH_-T61-	FACSIMILE_TRANSMISSION_-_AUTOMATIC_FAX_GROUP_3_-T62-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_300_BPS_-B11-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_1200_BPS_-B12-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_1200-75_BPS_-B13-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_2400_BPS_-B14-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_4800_BPS_-B15-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_9600_BPS_-B16-	DATA_CIRCUIT_DUPLEX_ASYNCHRONOUS_-_GENERAL_DATA_-B17-	DATA_CIRCUIT_DUPLEX_SYNCHRONOUS_-_1200_BPS_-B1A-	DATA_CIRCUIT_DUPLEX_SYNCHRONOUS_-_2400_BPS_-B1C-	DATA_CIRCUIT_DUPLEX_SYNCHRONOUS_-_4800_BPS_-B1D-	DATA_CIRCUIT_DUPLEX_SYNCHRONOUS_-_9600_BPS_-B1E-	DATA_CIRCUIT_DUPLEX_SYNCHRONOUS_-_GENERAL_DATA_-B1F-

OPERATOR_DETERMINED_BARRING_-_OPERATOR_DETERMINED_BARRING_-ODB-	CHANGE_USSD_BARRING_TYPE_-USSDTYP-


SEARCH_PARAMETER_-_LIMIT_FOR_SIMULTANEOUSLY_STARTED_SEARCH_PROCEDURES_-SLIMIT-	SEARCH_PARAMETER_-_NUMBER_OF_SEARCH_REPETITIONS_-SCOUNT-	SEARCH_PARAMETER_-_WAITING_INTERVAL_OF_AN_ANSWER_OF_A_SEARCH_REQUEST_-SINTER-	USE_OF_SEARCH_OPTIMIZATION_-SOPTIM-	USE_OF_TMSI_PAGE_REPETITION_-_MOBILE_TERMINATING_CALLS_-RTPMTC-	USE_OF_TMSI_PAGE_REPETITION_-_MOBILE_TERMINATING_SMS_-RTPMTS-	USE_OF_TMSI_PAGE_REPETITION_-_MOBILE_TERMINATING_USSDS_-RTPMTU-	USE_OF_TMSI_PAGE_REPETITION_-_MOBILE-TERMINATED_LOCATION_REQUEST_-RTPMTL-	ALLOW_TRANSFER_OF_TIME_INFORMATION_-SENDT-	ALLOW_TRANSFER_OF_NITZ_INFORMATION_DURING_LOCATION_UPDATE_-INTERLU-	ALLOW_TRANSFER_OF_NITZ_INFORMATION_DURING_INTRA-VLR_LOCATION_UPDATE_-INTRALU-	ALLOW_TRANSFER_OF_NITZ_INFORMATION_DURING_IMSI_ATTACH_-IMSIATCH-	ALLOW_TRANSFER_OF_NITZ_INFORMATION_DURING_PERIODIC_LOCATION_UPDATE_-PERILU-	GSM_SUBSCRIBER_TO_GSM_-RCGTOG-	GSM_SUBSCRIBER_TO_UMTS_-RCGTOU-	UMTS_SUBSCRIBER_TO_GSM_-RCUTOG-	UMTS_SUBSCRIBER_TO_UMTS_-RCUTOU-	IMSI_ANALYSIS_FAILURE_IN_GSM_NETWORK_-IAFRCG-	IMSI_ANALYSIS_FAILURE_IN_UMTS_NETWORK_-IAFRCU-	INFORM_PREVIOUS_VLR_-IPVLR-	HANDLING_MTC_FOR_PASSIVE_SUBSCRIBERS_-MTCPASS-	WELCOME_SM_CRITERION_-WSMCRIT-	TARGET_DB_FILL_RATIO_-TDBFR-

VLR_BACKUP_INTERVAL_-UTIME-	CONNECTION_DENY_TO_DXA_-DENYCONN-






            # Asignacion de parametros
            TYPE_OF_SPECIFIC_NUMBER = llaves[0]
            DIGITS = llaves[1]
            NUMBERING_PLAN = llaves[2]
            TYPE_OF_PREFIX = llaves[3]

            # Directorio raíz donde se encuentra el documento Excel
            dir_antes = os.getcwd()

            if accion == accion:
                # Lista para almacenar comandos MML
                mml = []
                mml_review = []

                # Cabecera de comando MML de creacion / actualizacion / borrado segun corresponda
                mml_command = "ZNBC:"
                mml_command_activate = "ZWWI:ALL;"
                mml_review.append(mml_command_activate)

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    if str(dataframe[TYPE_OF_SPECIFIC_NUMBER][index]) != 'nan' :
                        cont+=1
                        mml_command = Core.formar_mml(mml_command, dataframe[TYPE_OF_SPECIFIC_NUMBER][index],"=","","")
                        if str(dataframe[DIGITS][index]) != "nan":
                            mml_command =         Core.formar_mml(mml_command, dataframe[DIGITS][index],":","","")
                        if str(dataframe[NUMBERING_PLAN][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command, dataframe[NUMBERING_PLAN][index],":;","NP=","")
                        if str(dataframe[TYPE_OF_PREFIX][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command, dataframe[TYPE_OF_PREFIX][index],";","","")
                        mml.append(mml_command)

                        mml_command = "ZNBC:"
                        mml_command_activate = "ZNBI:"
"""
            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
