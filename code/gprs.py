from core import *

class GPRS(Core):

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
        hojas =  ['mme_connection', 'mme_parameter_set', 'sgsn_connection']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        #Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "mme_connection":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            EJ - GPRS Network Handling
            # EJJ OUTPUT SG/SV INTERFACE CONFIGURATION   :   ZEJJ:TYPE=SG,NAME=MME02TRI;
            # EJB CREATE SG/SV INTERFACE CONFIGURATION   :   ZEJB:TYPE=SG,NAME=MME02TRI,NBR=8:ADDR="10.224.25.66",FQDN="MMEC08.MMEGI8020.MME.EPC.MNC101.MCC732.3GPPNETWORK.ORG",PIND=0:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN992658","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'INTERFACE_TYPE_-TYPE-', 'SGSN-MME_NAME_-NAME-', 'SGSN-MME_NUMBER_-NBR-',
                      'SGSN-MME_PRIMARY_IP_ADDRESS_-ADDR-', 'UNIT_INDEX_IN_MSS_-IND-', 'SGSN-MME_FQDN_-FQDN-', 'SGSN-MME_PARAMETER_SET_INDEX_-PIND-',
                      'SIGNALLING_UNIT_IP_ADDRESS_-UIP-',  'ADMINISTRATIVE_STATE_OF_UDP_LINK_-ASTATE-',
                      'RESTART_COUNTER_FOR_UDP_LINKS_-RECNT-',    'EMERGENCY_STN-SR_NUMBER_-ESTNSR-', 'GMLC_ADDRESSS_FOR_EMERGENCY_SRVCC_CALL_-GMLC-']

            # Asignacion de parametros
            TYPE = llaves[2]
            NAME = llaves[3]
            NBR = llaves[4]
            ADDR = llaves[5]
            IND = llaves[6]
            FQDN = llaves[7]
            PIND = llaves[8]
            UIP = llaves[9]
            ASTATE = llaves[10]
            RECNT = llaves[11]
            ESTNSR = llaves[12]
            GMLC = llaves[13]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clase = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # EJJ OUTPUT SG/SV INTERFACE CONFIGURATION
                    #  ZEJJ:TYPE=SG,NAME=MME02TRI;
                    """
                        EJJ: [TYPE = <Interface type> | SG def],
                        [NAME = <MME name>... |
                        NBR = <MME number>... |
                        MMEGI = <MME group id> <option>] <all> def;
                    """
                    if str(dataframe[NAME][index]) != clase :
                        clase = str(dataframe[NAME][index])
                        mml_command_activate = "ZEJJ:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)

                    # EJB CREATE SG/SV INTERFACE CONFIGURATION
                    # ZEJB:TYPE=SG,NAME=MME02TRI,NBR=8:ADDR="10.224.25.66",FQDN="MMEC08.MMEGI8020.MME.EPC.MNC101.MCC732.3GPPNETWORK.ORG",PIND=0:;
                    """
                        EJB: [TYPE = <Interface type> | SG def],
                        NAME = <MME name>,
                        [NBR = <MME number> | <first free number> def ]:
                        ADDR = <MME primary IP address>,
                        FQDN = <MME FQDN>,
                        [PIND = <MME parameter set index> | 0 def ];
                    """
                    if str(dataframe[TYPE][index]) == 'SG' :
                        mml_command = "ZEJB:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NBR", valor=dataframe[NBR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR", valor=dataframe[ADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="FQDN", valor=dataframe[FQDN][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="PIND",valor=dataframe[PIND][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # EJB CREATE SG/SV INTERFACE CONFIGURATION
                    # ZEJB:TYPE=SG,NAME=MME02TRI,NBR=8:ADDR="10.224.25.66",FQDN="MMEC08.MMEGI8020.MME.EPC.MNC101.MCC732.3GPPNETWORK.ORG",PIND=0:;
                    """
                        Sv interface:
                        EJB: [TYPE = <Interface type> | SV def],
                        NAME = <SGSN/MME name>,
                        [NBR = <SGSN/MME number> | <first free number> def ]:
                        FQDN = <SGSN/MME FQDN>,
                        [PIND = <SGSN/MME parameter set index> | 0 def ],
                        [ESTNSR = <Emergency STN-SR number> | not defined def <option>],
                        [GMLC = <GMLC address for emergency SRVCC call> | not defined <option>],
                        ADDR = <SGSN/MME IP address>,
                        IND = <Unit index in MSS>,
                        UIP = <Unit IP address>,
                        [ASTATE = <Administrative state of UDP link> | DOWN def];
                    """
                    if str(dataframe[TYPE][index]) == 'SV' :
                        mml_command = "ZEJB:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NBR", valor=dataframe[NBR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FQDN", valor=dataframe[FQDN][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="PIND", valor=dataframe[PIND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESTNSR",valor=dataframe[ESTNSR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GMLC", valor=dataframe[GMLC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR", valor=dataframe[ADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IND", valor=dataframe[IND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UIP", valor=dataframe[UIP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASTATE", valor=dataframe[ASTATE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "sgsn_connection":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #         EJ - GPRS Network Handling
            # EJO OUTPUT SGSN   :   ZEJO:NAME=001:;
            # EJC CREATE SGSN   :   ZEJC:NAME=001,ADDR=573103150060:;
            # EJM MODIFY SGSN   :
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN992658","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'SGSN_NAME_-NAME-', 'SGSN_ADDRESS_-ADDR-',   'SGSN_DELAY_-DELAY-']

            # Asignacion de parametros
            NAME = llaves[2]
            ADDR = llaves[3]
            DELAY = llaves[4]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    cont+=1

                    # EJO OUTPUT SGSN
                    # ZEJO:NAME=001:;
                    """
                        EJO: [NAME = <SGSN name>] (default is all SGSNs) ;
                    """
                    if str(dataframe[NAME][index]) != 'nan':
                        mml_command_activate = "ZEJO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # EJC CREATE SGSN
                    # ZEJC:NAME=001,ADDR=573103150060:;
                    """
                        EJC: NAME = <sgsn name>, ADDR = <sgsn address> ;
                    """
                    if str(dataframe[NAME][index]) != "nan"  :
                        mml_command = "ZEJC:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR", valor=dataframe[ADDR][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # EJM MODIFY SGSN
                    # ZEJM:NAME=017,ADDR=573103154382,DELAY=0:;
                    """
                        EJM: NAME = <sgsn name> ,
                        (ADDR = <sgsn address> |
                        DELAY = <sgsn delay>) ...;
                    """
                    if str(dataframe[NAME][index]) != "nan"  :
                        mml_command = "ZEJM:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR", valor=dataframe[ADDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DELAY", valor=dataframe[DELAY][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "mme_parameter_set":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #         EJ - GPRS Network Handling
            # EJI INTERROGATE SG/SV INTERFACE PARAMETER SET DATA   :   ZEJI:TYPE=SG,;
            # EJN HANDLE SG/SV INTERFACE PARAMETER SET:
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN992658","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'OPERATION', 'INTERFACE_TYPE_-TYPE-',  'PARAMETER_SET_NAME_-PNAME-', 'PARAMETER_SET_INDEX_-PIND-',
                      'EXTRA_PAGING_DELAY_TIMER_-EPAGT-', 'VLR_FQDN_SENT_WITHOUT_LABEL_LENGTHS_-VFNOLEN-', 'SGSAP_SERVICE_ABORT_SUPPORTED_-SABORT-',
                      'SERVICE_AREA_CODE_OF_DEFAULT_SAI_-SAC-', '_LOCATION_AREA_CODE_OF_DEFAULT_SAI-NON-BROADCAST_LAI_-LAC-',
                      'MOBILE_COUNTRY_CODE_OF_DEFAULT_SAI-NON-BROADCAST_LAI_-MCC-',  'MOBILE_NETWORK_CODE_OF_DEFAULT_SAI-NON-BROADCAST_LAI_-MNC-',
                      'ECHO_INTERVAL_TIMER_-EINT-', 'ECHO_RESPONSE_TIMER_-ERESP-', 'ECHO_RETRANSMISSION_ATTEMPTS_-RETRA-', 'SRVCC_PS_TO_CS_COMPLETE_TIMER_-PSCS-',
                      'SRVCC_PS_TO_CS_COMPLETE_RETRANSMISSION_TIMER_-PSCSRE-', 'SRVCC_PS_TO_CS_COMPLETE_RETRANSMISSION_ATTEMPTS_-PSCSATT-',
                      'SECONDARY_LINK_USAGE_ALLOWED_-SECLNK-',  'SRVCC_CALL_INTERRUPTION_DURING_LU_FAILURE_-CALLINT-',
                      'ALLOCATION_AND_RETENTION_PRIORITY_USED_IN_SRVCC_CALL_-ARP-' ]

            # Asignacion de parametros
            OPERATION= llaves[2]
            TYPE = llaves[3]
            PNAME = llaves[4]
            PIND = llaves[5]
            EPAGT = llaves[6]
            VFNOLEN = llaves[7]
            SABORT = llaves[8]
            SAC = llaves[9]
            LAC = llaves[10]
            MCC = llaves[11]
            MNC = llaves[12]
            EINT = llaves[13]
            ERESP = llaves[14]
            RETRA = llaves[15]
            PSCS = llaves[16]
            PSCSRE = llaves[17]
            PSCSATT = llaves[18]
            SECLNK = llaves[19]
            CALLINT = llaves[20]
            ARP = llaves[21]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = ['ZEJI:TYPE=SG,;']

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # EJI INTERROGATE SG/SV INTERFACE PARAMETER SET DATA
                    # ZEJI:TYPE=SG,;
                    """
                        EJI: [TYPE = <interface type> | SG def],
                        [PNAME = <parameter set name>... |
                        PIND = <parameter set index>...] <all> def;
                    """
                    if str(dataframe[TYPE][index]) != 'nan':
                        mml_command_activate = "ZEJI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="PNAME",valor=dataframe[PNAME][index],separador=";", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="PIND",valor=dataframe[PIND][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # EJN HANDLE SG/SV INTERFACE PARAMETER SET
                    # ZEJN:MODIFY:TYPE=SG,PNAME=DEFAULT,PIND=0:EPAGT=0,SABORT=YES,VFNOLEN=YES;
                    """
                        EJN: MODIFY:
                        [TYPE = <Interface type> | SG def],
                        (PNAME = <parameter set name> |
                        PIND = <parameter set index>):
                        (EPAGT = <extra paging delay timer>,
                        SABORT = <SGsAP service abort supported> <option>,
                        VFNOLEN = <VLR FQDN sent w/o label lengths> <option>)...;
                    """
                    if str(dataframe[TYPE][index]) == 'SG' :
                        mml_command = "ZEJN:MODIFY:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PNAME", valor=dataframe[PNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PIND", valor=dataframe[PIND][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EPAGT", valor=dataframe[EPAGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SABORT", valor=dataframe[SABORT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VFNOLEN", valor=dataframe[VFNOLEN][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
