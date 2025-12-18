from core import *


class Signalling(Core):
    """
    Contiene metodos para mss
    """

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
        hojas_categoria =  ['global_title_analysis', 'global_title_data_record', 'global_title_results',
                  'ip_signalling_link_sets', 'sccp_subsystems', 'sctp_multihoming', 'sctp_parameters_set',
                  'ss7_own_signaling_point_code', 'ss7_services', 'ss7_signalling_route_sets']
        if hoja not in hojas_categoria:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0


        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "global_title_analysis":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # NBC CREATE OR ADD ANALYSIS       ZNBC:ITU=4,:TT=0,NP=1,NAI=3:300:123:;
            # NBI INTERROGATE OR SEARCH ANALYSIS  ZNBI:ITU=4:TT=0,NP=1,NAI=3,:300;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986328","green"))

            # llaves de la hoja:

            llaves = ['Unnamed: 0', 'ACTION $', 'DIGITS_-DIG-',
                      'LAST_GLOBAL_TITLE_ELEMENT_TO_BE_ANALYSED_-LAST-',
                      'GLOBAL_TITLE_INDICATOR_-_MNEM_-GTI-',
                      'GLOBAL_TITLE_INDICATOR_-_NUM_-GTI-', 'TRANSLATION_TYPE_-TT-',
                      'NUMBERING_PLAN_-NP-', 'NATURE_OF_ADDRESS_INDICATOR_-NAI-', 'RESULT',
                      'WGHT', 'UDT']

            DIGITS = llaves[2]
            LAST = llaves[3]
            MNEM_GTI = llaves[4]
            NUM_GTI = llaves[5]
            TT = llaves[6]
            NP = llaves[7]
            NAI = llaves[8]
            RESULT= llaves[9]
            WGHT= llaves[10]
            UDT= llaves[11]



            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # NBI INTERROGATE OR SEARCH ANALYSIS
                    # ZNBI:ITU=4:TT=0,NP=1,NAI=3,:300;
                    """
                        NBI: [ [ ITU=[<itu-t global title indicator> | <all> def] |
                        ANSI=[<ansi global title indicator> | <all> def] ] |
                        <all> def] :
                        [ TT=[<translation type> | <all> def] |
                        NP=[<numbering plan> | <all> def] |
                        NAI=[<nature of address indicator> | <all> def]]... :
                        [<digits>... | <all> def] :
                        [<result record index>... | <all> def] :
                        [NLE=[<number length> | <all> def] |
                        ATF=[<analysis type filter> | A def] |
                        ADF=[<analysis display format> | L def]]...;
                    """
                    if dataframe[MNEM_GTI][index] in ["ITU"] :
                        mml_command_activate = "ZNBI:"
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="ITU", valor=dataframe[NUM_GTI][index],separador=":",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="TT", valor=dataframe[TT][index],separador=",",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="NP", valor=dataframe[NP][index],separador=",",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="NAI", valor=dataframe[NAI][index],separador=":",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="", valor=dataframe[DIGITS][index],separador=":",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="RESULT", valor=dataframe[RESULT][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # NBC CREATE OR ADD ANALYSIS
                    # ZNBC:ITU=4,:TT=0,NP=1,NAI=3:300:123:;
                    """
                        NBC: [ [ [ ITU=[<itu-t global title indicator> | 4 def] |
                        ANSI=[<ansi global title indicator> | 2 def] ] |
                        ITU=4 def] |
                        LAST=[<last global title element to be analysed> | DIG def]]... :
                        [ TT=[<translation type> | 0 def] |
                        NP=[<numbering plan> | 1 def] |
                        NAI=[<nature of address indicator> | 4 def] ]... :
                        <digits>... :
                        <result record index>;
                    """
                    if dataframe[NUM_GTI][index] != "nan":
                        mml_command = "ZNBC:"
                        mml_command = Core.formar_mml(mml_command,parametro="ITU", valor=dataframe[NUM_GTI][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="LAST", valor=dataframe[LAST][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="TT", valor=dataframe[TT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="NP", valor=dataframe[NP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="NAI",valor= dataframe[NAI][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[DIGITS][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[RESULT][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "global_title_data_record":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # NAX INTERROGATE GLOBAL TITLE MODIFICATION DATA:   ZNAX:DN=1;
            # NAA CREATE GLOBAL TITLE MODIFICATION DATA:       ZNAA:ITU=4:NP=1,NAI=4,TT=0,:ADP=1,DIG=57;
            ##################################################################################################
            #ZNAA:ITU=4:NP=1,NAI=4,TT=0,:ADP=1,DIG=57;

            print(colored("Documento MML Commands a usar: DN986316","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'GT_MODIFICATION_NUMBER_-GTM-',
                      'OVERWRITE_METHOD_-OVERWR-', 'GLOBAL_TITLE_INDICATOR_-GTI-',
                      'TRANSLATION_TYPE_-TT-', 'NUMBERING_PLAN_-NP-',
                      'NATURE_OF_ADDRESS_-NAI-', 'ADD_DIGITS_POINTER_-ADP-', 'DIGITS_-DIG-',
                      'DELETE_DIGITS_COUNT_-DDC-', 'DELETE_DIGITS_POINTER_-DDP-' ]

            GTM = llaves[2]
            OVERWR = llaves[3]
            GTI = llaves[4]
            TT = llaves[5]
            NP = llaves[6]
            NAI = llaves[7]
            ADP = llaves[8]
            DIG = llaves[9]
            DDC = llaves[10]
            DDP = llaves[11]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                mml_command_activate = ""
                mml_command = ""
                cont=0

                for index, row in dataframe.iterrows():

                    # NAX INTERROGATE GLOBAL TITLE MODIFICATION DATA:
                    # ZNAX:DN=1;
                    """
                        NAX: ( RN = <global title reference record number> |
                        [ DN = <global title modification data record number>... |
                        <all> def] );
                    """
                    if dataframe[NP][index] != "nan":
                        mml_command_activate = "ZNAX:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="DN",valor=dataframe[GTM][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # NAA CREATE GLOBAL TITLE MODIFICATION DATA
                    # ZNAA:ITU=4:NP=1,NAI=4,TT=0,:ADP=1,DIG=57;
                    """
                        NAA: [ [ ITU = <itu-t global title indicator> | 4 def ] |
                        [ ANSI = <ansi global title indicator> | 2 def ] |
                        ITU = 4 def ]:

                        [ [ TT = <translation type> ] |
                        [ NP = <numbering plan> | 1 def ] |
                        [ NAI = <nature of address indicator> | 4 def ] ]... :

                        [ [ DDC = <delete digits count> | 0 def ] |
                        DDP = <delete digits pointer> |
                        ADP = <add digits pointer> |
                        DIG = <digits> ]... :

                        [ [ GTM = <global title modification data record number> |
                        <the first free record> def ]
                        [ OVERWR = Y | N | <ask user confirmation> def ] ]... ;
                    """
                    if dataframe[NP][index] != "nan":
                        mml_command = "ZNAA:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[GTI][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TT",valor=dataframe[TT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NP",valor= dataframe[NP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAI",valor=dataframe[NAI][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DDC",valor=dataframe[DDC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DDP",valor=dataframe[DDP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADP",valor=dataframe[ADP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIG",valor=dataframe[DIG][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTM",valor=dataframe[GTM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OVERWR",valor=dataframe[OVERWR][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ip_signalling_link_sets":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # OYC CREATE ASSOCIATION SET:              ZOYC:MGVE4NA0:C:M3UA:;
            # OYA ADD ASSOCIATION TO ASSOCIATION SET:  ZOYA:MGVE4NA0:IPDU,3:SIGTRAN:;
            # OYP MANAGE ASSOCIATION IP ADDRESSES:
            #     ZOYP:M3UA:MGVE4NA0,0:"10.40.119.129","10.41.119.129",2986:"10.40.119.65",27,"10.41.119.65",27,1042:;
            # OYS MODIFY ASSOCIATION STATE:    ZOYS:M3UA:MGVE4NA0,0:ACT:;
            # OYX CREATE SCTP ASSOCIATION   :   ZOYX:TOMSS1:IUA:S:CCSU,0:IETF:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN09172562","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SIGNALING_NETWORK', 'SIGNALING_POINT_CODE',
                        'SIGNALING_LINK_SET_NAME', 'SIGNALING_LINK_NUMBER',
                        'ASSOCIATION_SET_NAME', 'NEW_ASSOCIATION_SET_NAME_-NAME-',
                        'ASSOCIATION_INDEX', 'ASSOSIATION_SET_ROLE_-ROLE-', 'SCTP_USER',
                        'SOURCE_IP_ADDRESS_1', 'SOURCE_IP_ADDRESS_2', 'SOURCE_SCTP_PORT_NUMBER',
                        'PRIMARY_DESTINATION_IP_ADDRESS', 'PRIMARY_NETMASK_LENGTH',
                        'PREFIX_LENGTH', 'SECONDARY_DESTINATION_IP_ADDRESS',
                        'SECONDARY_NETMASK_LENGTH', 'DESTINATION_SCTP_PORT_NUMBER', 'UNIT_TYPE',
                        'UNIT_INDEX', 'PARAMETER_SET_NAME', 'MAXIMUM_STREAM_COUNT',
                        'SCTP_USER_SPECIFICATION_VERSION_-VERSION-',
                        'M3UA_SPECIFICATION_VERSION_-M3UA-', 'TRAFFIC_MODE_TYPE_-TRAFFIC-',
                        'ASP_MESSAGES_-ASP-', 'REGISTARTION_REQUEST_-REG-',
                        'NETWORK_APPEARANCE_-NETWORK-', 'SSNM_MESSAGE_BROADCAST_-SSNM-',
                        'SENDING_OF_ASP_MESSAGES_IN_IPSP_CONNECTION_-IPSP-',
                        'ROUTING_CONTEXT_-ROUTING-', 'FIRST_DATA_STREAM_NUMBER_-FIRST-',
                        'M3UA_MESSAGES_BUNDLING_-BUNDLING-', 'ASSOCIATION_IDENTIFICATION',
                        'NETMASK-PREFIX_LENGTH', 'SOURCE_ADDRESSES', 'SCTP_ASSOCIATION_NAME',
                        'DESTINATION_IP_ADDRESS', 'STREAM_COUNT', 'SCTP_PARAMETER_SET', 'STATE',
                        'ROLE' ]

            SIGNALING_NETWORK= llaves[2]
            SIGNALING_POINT_CODE= llaves[3]
            SIGNALING_LINK_SET_NAME= llaves[4]
            SIGNALING_LINK_NUMBER= llaves[5]
            ASSOCIATION_SET_NAME= llaves[6]
            NAME = llaves[7]
            ASSOCIATION_INDEX= llaves[8]
            ROLE = llaves[9]
            SCTP_USER= llaves[10]
            SOURCE_IP_ADDRESS_1= llaves[11]
            SOURCE_IP_ADDRESS_2= llaves[12]
            SOURCE_SCTP_PORT_NUMBER= llaves[13]
            PRIMARY_DESTINATION_IP_ADDRESS= llaves[14]
            PRIMARY_NETMASK_LENGTH= llaves[15]
            PREFIX_LENGTH= llaves[16]
            SECONDARY_DESTINATION_IP_ADDRESS= llaves[17]
            SECONDARY_NETMASK_LENGTH= llaves[18]
            DESTINATION_SCTP_PORT_NUMBER= llaves[19]
            UNIT_TYPE= llaves[20]
            UNIT_INDEX= llaves[21]
            PARAMETER_SET_NAME= llaves[22]
            MAXIMUM_STREAM_COUNT= llaves[23]
            VERSION = llaves[24]
            M3UA = llaves[25]
            TRAFFIC = llaves[26]
            ASP = llaves[27]
            REG = llaves[28]
            NETWORK = llaves[29]
            SSNM = llaves[30]
            IPSP = llaves[31]
            ROUTING = llaves[32]
            FIRST = llaves[33]
            BUNDLING = llaves[34]
            ASSOCIATION_IDENTIFICATION= llaves[35]
            NETMASK = llaves[36]
            SOURCE_ADDRESSES= llaves[37]
            SCTP_ASSOCIATION_NAME= llaves[38]
            DESTINATION_IP_ADDRESS= llaves[39]
            STREAM_COUNT= llaves[40]
            SCTP_PARAMETER_SET= llaves[41]
            STATE= llaves[42]
            ROLE2= llaves[43]

            if accion == accion:
                mml = []
                mml_activate = []
                asociacion = ""
                asociacion2 = ""

                cont=0
                for index, row in dataframe.iterrows():

                    # OYC CREATE ASSOCIATION SET:
                    # ZOYC:MGVE4NA0:C:M3UA:;
                    """
                        OYC: <association set name>:
                        <role>:
                        [SCTP USER | M3UA def];
                    """
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) != asociacion and str(dataframe[SIGNALING_LINK_SET_NAME][index]) != "nan":
                        asociacion = dataframe[ASSOCIATION_SET_NAME][index]
                        mml_command = "ZOYC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ROLE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[SCTP_USER][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                        # OYM MODIFY ASSOCIATION SET
                        #
                        """
                            OYM: <association set name>:
                            (NAME = <new association set name> |
                            ROLE = <association set role> |
                            VERSION = <M3UA specification version> |
                            TRAFFIC = <traffic mode type> |
                            ASP = <ASP messages> |
                            REG = <registration request> |
                            SSNM = <SSNM messages broadcasts to all ASPs> |
                            NETWORK = <network appearance> |
                            IPSP = <sending of ASP messages in IPSP connection> |
                            ROUTING = <routing context> |
                            FIRST = <first data stream number> |
                            PARAMSET = <parameter set> |
                            TACK = <acknowledgement timer for ASPSM and ASPTM> |
                            HB = <M3UA hb interval> |
                            DELAY = <activation delay>);
                        """
                        if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion and str(dataframe[SIGNALING_LINK_SET_NAME][index]) != "nan":
                            mml_command = "ZOYM:"
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="ROLE",valor=dataframe[ROLE][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="VERSION",valor=dataframe[VERSION][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="TRAFFIC",valor= dataframe[TRAFFIC][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="ASP",valor=dataframe[ASP][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="REG",valor=dataframe[REG][index],separador=",",comillas="\"")
                            mml_command = Core.formar_mml(mml_command, parametro="SSNM",valor=dataframe[SSNM][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="NETWORK",valor=dataframe[NETWORK][index],separador=",",comillas="\"")
                            mml_command = Core.formar_mml(mml_command, parametro="IPSP",valor=dataframe[IPSP][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="ROUTING",valor=dataframe[ROUTING][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="FIRST",valor=dataframe[FIRST][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="PARAMSET",valor=dataframe[PARAMETER_SET_NAME][index],separador=";",comillas="")
                            mml.append(mml_command)
                            cont+=1

                        # OYI INTERROGATE ASSOCIATION SET
                        #
                        """
                            OYI: [[ NAME = <association set name> | NBR = <association set number>...] | <all>
                            def]: [A | H | H def];
                        """
                        if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion and str(dataframe[SIGNALING_LINK_SET_NAME][index]) != "nan":
                            mml_command_activate = "ZOYI:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":A;",comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1


                    # OYA ADD ASSOCIATION TO ASSOCIATION SET:
                    # ZOYA:MGVE4NA0:IPDU,3:SIGTRAN:;
                    """
                        OYA: <association set name>:
                        <unit type>, <unit index>:
                        <parameter set name>:
                        [prio | NORMAL def];
                    """
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion and str(dataframe[SIGNALING_LINK_SET_NAME][index]) != "nan":
                        mml_command = "ZOYA:"
                        mml_command = Core.formar_mml(mml_command,parametro= "", valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[UNIT_TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[UNIT_INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[PARAMETER_SET_NAME][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OYP MANAGE ASSOCIATION IP ADDRESSES:
                    # ZOYP:M3UA:MGVE4NA0,0:"10.40.119.129","10.41.119.129",2986:"10.40.119.65",27,"10.41.119.65",27,1042:;
                    """
                        ZOYP: <SCTP user>:
                        <association set name>,
                        <association index>:
                        <source address 1>, [source address 2],
                        [source port]:
                        <primary destination address>, [netmask/prefix],
                        [secondary destination address], [netmask/prefix]:
                        [destination port];
                    """
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion and str(dataframe[SIGNALING_LINK_SET_NAME][index]) != "nan":
                        mml_command = "ZOYP:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SCTP_USER][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ASSOCIATION_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SOURCE_IP_ADDRESS_1][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor= dataframe[SOURCE_IP_ADDRESS_2][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SOURCE_SCTP_PORT_NUMBER][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIMARY_DESTINATION_IP_ADDRESS][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIMARY_NETMASK_LENGTH][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SECONDARY_DESTINATION_IP_ADDRESS][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SECONDARY_NETMASK_LENGTH][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DESTINATION_SCTP_PORT_NUMBER][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OYX CREATE SCTP ASSOCIATION   :
                    # ZOYX:MME01VEN01:SGSAP:S:GISU,0:SGS::;
                    """
                        ZOYX: <SCTP association name>:
                        <SCTP user>:
                        <role>:
                        <unit>, <index>:
                        <SCTP parameter set>:
                        [stream count | 64 def];
                    """
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) != asociacion2 and str(dataframe[SIGNALING_LINK_SET_NAME][index]) == "nan":
                        asociacion2 = dataframe[ASSOCIATION_SET_NAME][index]
                        mml_command = "ZOYX:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SCTP_USER][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ROLE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_SET_NAME][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OYP MANAGE ASSOCIATION IP ADDRESSES:
                    # ZOYP:SGSAP:MME01VEN01:"10.61.158.2","10.61.159.2",29118:"10.224.1.108",,"10.224.1.116",,:;
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion2 and str(dataframe[SIGNALING_LINK_SET_NAME][index]) == "nan":
                        asociacion = dataframe[ASSOCIATION_SET_NAME][index]
                        mml_command = "ZOYP:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SCTP_USER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[SOURCE_IP_ADDRESS_1][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[SOURCE_IP_ADDRESS_2][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[SOURCE_SCTP_PORT_NUMBER][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIMARY_DESTINATION_IP_ADDRESS][index],separador=",,", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro= "",valor=dataframe[SECONDARY_DESTINATION_IP_ADDRESS][index],separador=",,:;",comillas="\"")
                        mml.append(mml_command)
                        cont+=1


                    # OYV INTERROGATE SCTP ASSOCIATION DATA
                    # ZOYV:SGSAP:NAME=MME01VEN01:A;
                    """
                        OYV: <SCTP user>:[[ NAME = <SCTP association name> | NBR = <SCTP association number>...] | <all> def]:
                        [A | H | H def];
                    """
                    if str(dataframe[ASSOCIATION_SET_NAME][index]) == asociacion2 and str(dataframe[SIGNALING_LINK_SET_NAME][index]) == "nan":
                        asociacion = dataframe[ASSOCIATION_SET_NAME][index]
                        mml_command_activate = "ZOYV:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SCTP_USER][index],separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[ASSOCIATION_SET_NAME][index],separador=":A;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "sctp_multihoming":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # OYN CONFIGURE SOURCE IP ADDRESSES FOR SCTP:   ZOYN:IPDU,3:IPV4:"10.40.119.129","10.41.119.129":;
            # OYL INTERROGATE SOURCE IP ADDRESSES FOR SCTP: ZOYL:IPDU,;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN09172562","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_INDEX',
                      'IP_ADDRESS_VERSION', 'PRIMARY_SOURCE_IP_ADDRESS',
                      'SECONDARY_SOURCE_IP_ADDRESS']

            UNIT_TYPE= llaves[2]
            UNIT_INDEX= llaves[3]
            IP_ADDRESS_VERSION= llaves[4]
            PRIMARY_SOURCE_IP_ADDRESS= llaves[5]
            SECONDARY_SOURCE_IP_ADDRESS= llaves[6]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # OYL INTERROGATE SOURCE IP ADDRESSES FOR SCTP
                    # ZOYL:IPDU,;
                    """
                       OYL: [ <unit type>, <unit index> ]:;
                    """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command_activate = "ZOYL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[UNIT_INDEX][index],separador=":;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # OYN CONFIGURE SOURCE IP ADDRESSES FOR SCTP:
                    # ZOYN:IPDU,3:IPV4:"10.40.119.129","10.41.119.129":;
                    """
                        OYN: <unit type>, <unit index>:
                        <IP address version>:
                        <primary source IP address for SCTP>,
                        [secondary source IP address for SCTP];
                    """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command = "ZOYN:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[IP_ADDRESS_VERSION][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIMARY_SOURCE_IP_ADDRESS][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SECONDARY_SOURCE_IP_ADDRESS][index],separador=";",comillas="\"")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "sctp_parameters_set":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # OYE CREATE PARAMETER SET:  ZOYE:SCTP:SS7:;
            # OYT MODIFY PARAMETER SET: ZOYT:H248:RTOMIN=150:;
            # OYO OYO INTERROGATE PARAMETER SET: ZOYO:NAME=H248;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN09172562","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NUMBER',
                      'PARAMETER_SET_NAME_-NAME-', 'SOURCE_PARAMETER_SET_NAME',
                      'RTO_MIN_-RTOMIN-', 'RTO_MAX_-RTOMAX-', 'RTO_INITIAL_-RTOINIT-',
                      'SACK_PERIOD_-SACK-', 'HB_INTERVAL_-HB-', 'PATH_MAX_RETRANS_-PATH-',
                      'ASSOCIATION_MAX_RETRANS_-ASSOC-', 'CHECKSUM_MODE_-CHECKSUM-',
                      'M3UA_BUNDLING_IN_SCTP_-BUNDLING-']

            PARAMETER_SET_NUMBER= llaves[2]
            NAME = llaves[3]
            SOURCE_PARAMETER_SET_NAME= llaves[4]
            RTOMIN = llaves[5]
            RTOMAX = llaves[6]
            RTOINIT = llaves[7]
            SACK = llaves[8]
            HB = llaves[9]
            PATH = llaves[10]
            ASSOC = llaves[11]
            CHECKSUM = llaves[12]
            BUNDLING = llaves[13]


            # Directorio antes de ir al nuevo directorio
            dir_antes = os.getcwd()

            if accion == "CREATE":
                mml = []
                mml_review = []

                cont=0

                for index, row in dataframe.iterrows():

                    # OYO OYO INTERROGATE PARAMETER SET:
                    # ZOYO:NAME=H248;
                    """
                        OYO: [[ NAME = <parameter set name> | NBR = <parameter set number>] | <all>
                        def];
                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command_review = "ZOYO:"
                        mml_command_review = Core.formar_mml(mml_command_review, parametro="NAME",valor=dataframe[NAME][index],separador=";",comillas="")
                        mml_review.append(mml_command_review)
                        cont+=1

                    # OYE CREATE PARAMETER SET:
                    # ZOYE:SCTP:SS7:;
                    """
                        OYE: <parameter set name>:
                        <source parameter set name>;
                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYE:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NAME][index],separador=":SS7:;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OYT MODIFY PARAMETER SET
                    # ZOYT:SCTP:RTOMIN=150:;
                    """
                        OYT: <parameter set name>:
                        [NAME = <new parameter set name> |
                        RTOMIN = <RTO.min> |
                        RTOMAX = <RTO.max> |
                        RTOINIT = <RTO.initial> |
                        HB = <HB.INTERVAL> |
                        SACK = <SACK period> |
                        PATH = <PATH.MAX.RETRANS> |
                        ASSOC = <ASSOCATION.MAX.RETRANS| |
                        CHECKSUM = <checksum> |
                        BUNDLING = <M3UA messages bundling in SCTP level>
                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RTOMIN",valor=dataframe[RTOMIN][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RTOMAX",valor=dataframe[RTOMAX][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RTOINIT",valor=dataframe[RTOINIT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HB",valor=dataframe[HB][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SACK",valor=dataframe[SACK][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PATH",valor=dataframe[PATH][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASSOC",valor=dataframe[ASSOC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHECKSUM",valor=dataframe[CHECKSUM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BUNDLING",valor=dataframe[BUNDLING][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:RTOMAX=200:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor= dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RTOMAX",valor=dataframe[RTOMAX][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:RTOINIT=3000:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="RTOINIT", valor=dataframe[RTOINIT][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:SACK=110:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="SACK", valor=dataframe[SACK][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:HB=1000:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="HB", valor=dataframe[HB][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:PATH=2:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="PATH", valor=dataframe[PATH][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:ASSOC=4:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASSOC",valor=dataframe[ASSOC][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:CHECKSUM=1:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="CHECKSUM", valor=dataframe[CHECKSUM][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZOYT:SCTP:BUNDLING=Y:;
                    """

                    """
                    if dataframe[PARAMETER_SET_NUMBER][index] != "nan":
                        mml_command = "ZOYT:"
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="BUNDLING", valor=dataframe[BUNDLING][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_review )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_own_signaling_point_code":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # NRP MODIFY OWN SIGNALLING POINT DATA:  ZNRP:NA0,07A7,MSVE2,STP:STAND=ITU-T:1:;
            # NRI INTERROGATE SIGNALLING POINT DATA: ZNRI:NA0,07A7:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986437","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SIGNALING_NETWORK_TYPE',
                      'SIGNALING_POINT_CODE', 'SIGNALING_POINT_NAME',
                      'OWN_SIGNALING_POINT_HANDLING', 'SS7_STANDARD_-STAND-',
                      'NUMBER_OF_SPC_SUBFIELDS', 'SPC_SUBFIELD_LENGTHS',
                      'ADDITIONAL_DESTINATION_POINT_CODE', 'DESTINATION_POINT_CODE' ]

            SIGNALING_NETWORK_TYPE= llaves[2]
            SIGNALING_POINT_CODE= llaves[3]
            SIGNALING_POINT_NAME= llaves[4]
            OWN_SIGNALING_POINT_HANDLING= llaves[5]
            STAND = llaves[6]
            NUMBER_OF_SPC_SUBFIELDS= llaves[7]
            SPC_SUBFIELD_LENGTHS= llaves[8]
            ADDITIONAL_DESTINATION_POINT_CODE= llaves[9]
            DESTINATION_POINT_CODE= llaves[10]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # NRI INTERROGATE SIGNALLING POINT DATA
                    # ZNRI:NA0,07A7:;
                    """
                        NRI: <signalling network>,
                        [ <signalling point codes>... | <all> def ];
                    """
                    if dataframe[SIGNALING_NETWORK_TYPE][index] != "nan":
                        mml_command_activate = "ZNRI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor= dataframe[SIGNALING_NETWORK_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="", valor=dataframe[SIGNALING_POINT_CODE][index],separador=":;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # NRP MODIFY OWN SIGNALLING POINT DATA
                    # ZNRP:NA0,07A7,MSVE2,STP:STAND=ITU-T:1:;
                    """
                        NRP: <signalling network>, <signalling point code>,
                        <signalling point name>, <own signalling point handling>:
                        [ <ss7 standard> ]:
                        [ <number of spc subfields> ]:
                        [ <spc subfield lengths> ];
                    """
                    if dataframe[SIGNALING_NETWORK_TYPE][index] != "nan":
                        mml_command = "ZNRP:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SIGNALING_NETWORK_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SIGNALING_POINT_CODE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SIGNALING_POINT_NAME][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[OWN_SIGNALING_POINT_HANDLING][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[STAND][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NUMBER_OF_SPC_SUBFIELDS][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SPC_SUBFIELD_LENGTHS][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_services":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # NPC CREATE SERVICE:          ZNPC:IN0,03,SCCP:Y:Y,0208,010F:;
            # NPI INTERROGATE SERVICES:    ZNPI:IN0,03:A:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN986425","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SERVICE_INFORMATION_OCTET',
                      'SIGNALING_NETWORK_TYPE', 'SERVICE_INDICATOR_INDEX',
                      'SERVICE_INDICATOR_NAME', 'SERVICE_EXISTING_FOR_STP_MESSAGES',
                      'SERVICE_EXISTING_FOR_USER_PART_OF_OWN_SIGNALING_POINT',
                      'PRIMARY_PROCESS_FAMILY', 'SECONDARY_PROCESS_FAMILY', 'CIC_LENGTH',
                      'REQUEST_SERVICE', 'SERVICE_INDICATOR_SELECTION']

            SERVICE_INFORMATION_OCTET= llaves[2]
            SIGNALING_NETWORK_TYPE= llaves[3]
            SERVICE_INDICATOR_INDEX= llaves[4]
            SERVICE_INDICATOR_NAME= llaves[5]
            SERVICE_EXISTING_FOR_STP_MESSAGES= llaves[6]
            OWN_SIGNALING_POINT= llaves[7]
            PRIMARY_PROCESS_FAMILY= llaves[8]
            SECONDARY_PROCESS_FAMILY= llaves[9]
            CIC_LENGTH= llaves[10]
            REQUEST_SERVICE= llaves[11]
            SERVICE_INDICATOR_SELECTION= llaves[12]

            if accion == accion:
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # NPI INTERROGATE SERVICES:
                    # ZNPI:IN0,03:A:;
                    """
                        NPI: [ < signalling network > | < all > def ] ,
                        [ < service indicator index > | < all > def ] :
                        [ O | L | A def ] ;
                    """
                    if dataframe[SIGNALING_NETWORK_TYPE][index].strip() != "nan":
                        mml_command_activate = "ZNPI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[SIGNALING_NETWORK_TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor= dataframe[SERVICE_INDICATOR_INDEX][index],separador=":A:;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # NPC CREATE SERVICE:
                    # ZNPC:IN0,03,SCCP:Y:Y,0208,010F:;
                    """
                        NPC: < signalling network > ,
                        < service indicator index > ,
                        < service indicator name > :
                        ( Y | N | T ) :
                        ( Y | N ) , < primary process family > ,
                        [ < secondary process family > ] ;
                    """
                    if dataframe[SIGNALING_NETWORK_TYPE][index].strip() != "nan":
                        mml_command = "ZNPC:"
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[SIGNALING_NETWORK_TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[SERVICE_INDICATOR_INDEX][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[SERVICE_INDICATOR_NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[SERVICE_EXISTING_FOR_STP_MESSAGES][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[OWN_SIGNALING_POINT][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor= dataframe[PRIMARY_PROCESS_FAMILY][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="", valor=dataframe[SECONDARY_PROCESS_FAMILY][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1


            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "global_title_results":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              NA - Global Title Result Handling
            # NAI INTERROGATE TRANSLATION RESULTS   :   ZNAI:NET=NA0,DPC=07A7:ALL:;
            # NAC CREATE TRANSLATION RESULT         :   ZNAC:NET=NA0,DPC=07A7,RI=GT,::GTR=1,LOAD=,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986316","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'GT_RESULT_-GTR-',
                        'OVERWRITE_METHOD_-OVERWR-',
                        'PRIMARY_INFORMATION_-_PRIMARY_NETWORK_-NET-',
                        'PRIMARY_INFORMATION_-_PRIMARY_DPC_-DPC-',
                        'PRIMARY_INFORMATION_-_PRIMARY_ROUTING_INDICATOR_-RI-',
                        'PRIMARY_INFORMATION_-_PRIMARY_PRIO_-PRIO-',
                        'PRIMARY_INFORMATION_-_PRIMARY_SUBSYSTEM_NUMBER_-SSN-',
                        'PRIMARY_INFORMATION_-_PRIMARY_GT_DATA_RECORD_NUMBER_FOR_CALLED_ADDRESS_-GTMD-',
                        'PRIMARY_INFORMATION_-_PRIMARY_GT_DATA_RECORD_NUMBER_FOR_CALLING_ADDRESS_-GTMG-',
                        'PRIMARY_INFORMATION_-_PRIMARY_GT_DATA_RECORD_NUMBER_DELETION_FOR_CALLED_ADDRESS_-GTDD-',
                        'PRIMARY_INFORMATION_-_PRIMARY_GT_DATA_RECORD_NUMBER_FOR_DELETION_CALLING_ADDRESS_-GTDG-',

                        'SECONDARY_INFORMATION_-_SECONDARY_NETWORK_-NET-',
                        'SECONDARY_INFORMATION_-_SECONDARY_DPC_-DPC-',
                        'SECONDARY_INFORMATION_-_SECONDARY_ROUTING_INDICATOR_-RI-',
                        'SECONDARY_INFORMATION_-_SECONDARY_PRIO_-PRIO-',
                        'SECONDARY_INFORMATION_-_SECONDARY_SUBSYSTEM_NUMBER_-SSN-',
                        'SECONDARY_INFORMATION_-_SECONDARY_GT_DATA_RECORD_NUMBER_FOR_CALLED_ADDRESS_-GTMD-',
                        'SECONDARY_INFORMATION_-_SECONDARY_GT_DATA_RECORD_NUMBER_FOR_CALLING_ADDRESS_-GTMG-',
                        'SECONDARY_INFORMATION_-_SECONDARY_GT_DATA_RECORD_NUMBER_DELETION_FOR_CALLED_ADDRESS_-GTDD-',
                        'SECONDARY_INFORMATION_-_SECONDARY_GT_DATA_RECORD_NUMBER_FOR_DELETION_CALLING_ADDRESS_-GTDG-',

                        'SPECIAL_HANDLING_INDICATION_-SPECIAL-',
                        'BACKUP_SUBSYSTEM_INDICATION_-BACKUP-',
                        'LOAD_SHARING_HANDLING_INDICATION_-LOAD-',
                        'LOAD_SHARING_INDEX_-IND-',
                        'ANALYSE_CALLING_GT_-ACGT-',
                        'TC_CHECKING_-TCC-',

                        'LOAD_SHARING_-_NETWORK_FOR_LOAD_SHARING_-LNET-',
                        'LOAD_SHARING_-_DESTINATION_POINT_CODE_FOR_LOAD_SHARING_-LDPC-',
                        'LOAD_SHARING_-_ROUTING_INDICATOR_FOR_LOAD_SHARING_-LRI-',
                        'LOAD_SHARING_-_PRIORITY_-LPRIO-',
                        'LOAD_SHARING_-_SUBSYSTEM_NUMBER_FOR_LOAD_SHARING_-LSSN-',
                        'LOAD_SHARING_-_GLOBAL_TITLE_MODIFICATION_DATA_RECORD_NUMBER_FOR_CALLED_ADDRESS_LOAD_SHARING_-_LGTMD',
                        'LOAD_SHARING_-_GLOBAL_TITLE_MODIFICATION_DATA_RECORD_NUMBER_FOR_CALLING_ADDRESS_LOAD_SHARING_-_LGTMG',

                        'WGHT', 'RESULT_STATE_MODIFICATION',
                        'RESULT_PRIORITY',

                        'BACKUP_SUBSYSTEM_-_INPUT_SUBSYSTEM_FOR_BACKUP_-ISSN-',
                        'BACKUP_SUBSYSTEM_-_REPLICATIVE_NETWORK_-RNET-',
                        'BACKUP_SUBSYSTEM_-_REPLICATIVE_DESTINATION_POINT_CODE_-RDPC-',
                        'BACKUP_SUBSYSTEM_-_REPLICATIVE_SUBSYSTEM_NUMBER_-RSSN-',
                        'BACKUP_SUBSYSTEM_-_REPLICATIVE_SUBSYSTEM_NUMBER_DELECTION_-RSSD-',
                        'MISC_-_CHANGE_XUDT_TO_UDT_-UDT-' ]

            GTR = llaves[2]
            OVERWR = llaves[3]
            NET = llaves[4]
            DPC = llaves[5]
            RI = llaves[6]
            PRIO = llaves[7]
            SSN = llaves[8]
            GTMD = llaves[9]
            GTMG = llaves[10]
            GTDD = llaves[11]
            GTDG = llaves[12]

            NETS = llaves[13]
            DPCS = llaves[14]
            RIS = llaves[15]
            PRIOS = llaves[16]
            SSNS = llaves[17]
            GTMDS = llaves[18]
            GTMGS = llaves[19]
            GTDDS = llaves[20]
            GTDGS = llaves[21]

            SPECIAL = llaves[22]
            BACKUP = llaves[23]
            LOAD = llaves[24]
            IND = llaves[25]
            ACGT = llaves[26]
            TCC = llaves[27]
            LNET = llaves[28]
            LDPC = llaves[29]
            LRI = llaves[30]
            LPRIO = llaves[31]
            LSSN = llaves[32]
            LGTMD = llaves[33]
            LGTMG = llaves[34]
            WGHT= llaves[35]
            RESULT_STATE_MODIFICATION= llaves[36]
            RESULT_PRIORITY= llaves[37]
            ISSN = llaves[38]
            RNET = llaves[39]
            RDPC = llaves[40]
            RSSN = llaves[41]
            RSSD = llaves[42]
            UDT = llaves[43]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                net = ""
                dpc = ""
                cont=0

                for index, row in dataframe.iterrows():


                    # NAI INTERROGATE TRANSLATION RESULTS   :
                    # # ZNAI:NET=NA0,DPC=07A7:ALL:;
                    """
                        NAI: [ [ RES = <result index>... | <all> def ] |
                        NET = <network>, [ DPC = <destination point code>... |
                        <all> def ] ]:
                        [ <interrogation information> | <all> def ]:
                        [ ISSN = <input subsystem for backup> | <all> def ];
                    """
                    if str(dataframe[NET][index]) != 'nan' :
                        mml_command_activate = "ZNAI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NET",valor=dataframe[NET][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="DPC",valor=dataframe[DPC][index],separador=":ALL:", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ISSN",valor=dataframe[ISSN][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1



                    # ZNAC:NET=NA0,DPC=07A7,RI=GT,::GTR=1,LOAD=,:;
                    """
                        NAC: ( NET = <primary network> |
                        DPC = <primary destination point code> |
                        [ RI = <primary routing indicator> | SSN def ] |
                        SSN = <primary subsystem number> |
                        GTMD = <primary global title modification data record number for called
                        address> |
                        GTMG = <primary global title modification data record number for calling
                        address> |
                        [ PRIO = <priority for destination> | 1 def ]:
                        [ WGHT = <weight for the destination> | 1 def ])... :


                        [ NET = <secondary network> |
                        DPC = <secondary destination point code> |
                        [ RI = <secondary routing indicator> | SSN def ] |
                        SSN = <secondary subsystem number> |
                        GTMD = <secondary global title modification data record number for called  address> |
                        GTMG = <secondary global title modification data record number for calling address> |
                        [ PRIO = <priority for destination> | 1 def ]|
                        [ WGHT = <weight for the destination> | 1 def ]| ]... :


                        [ [ GTR = <global title translation result record number> |
                        <the first free record> def ] |
                        [ OVERWR = Y | N | <ask user confirmation> def ]
                        [ BACKUP = Y | N def ] |
                        [ SPECIAL = Y | N def ] |
                        [ LOAD = Y | N def ] |
                        [ ACGT = Y | N def ] |
                        [ TCC = Y | N def ] |
                        [ UDT = Y | N def ] | ... :


                        [[ ISSN = <input subsystem for backup> |
                        RNET = <replicative network> |
                        RDPC = <replicative destination point code> |
                        RSSN = <replicative subsystem> | ]|
                        [ LNET = <network for load sharing> |
                        LDPC = <destination point code for load sharing> |
                        LRI = <routing indicator for load sharing> |
                        LSSN = <subsystem number for load sharing> |
                        LGTMD = <global title data modification record number of called address for load sharing> |
                        LGTMG = <global title data modification record number of calling address for load sharing> |
                        LPRIO = <piority for load sharing>|1–3|
                        LWGHT = <weight for the destination> ]]... ;
                    """
                    if net != dataframe[GTR][index] != 'nan' :
                        mml_command = "ZNAC:"
                        mml_command = Core.formar_mml(mml_command, parametro="NET", valor=dataframe[NET][index] ,separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DPC", valor=dataframe[DPC][index] ,separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RI",valor=dataframe[RI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSN",valor=dataframe[SSN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTMD",valor=dataframe[GTMD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTMG",valor=dataframe[GTMG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRIO",valor=dataframe[PRIO][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="WGHT",valor=dataframe[WGHT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NET", valor=dataframe[NETS][index] ,separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DPC", valor=dataframe[DPCS][index] ,separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RI",valor=dataframe[RIS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSN",valor=dataframe[SSNS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTMD",valor=dataframe[GTMDS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTMG",valor=dataframe[GTMGS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRIO",valor=dataframe[PRIOS][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="WGHT",valor=dataframe[WGHT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GTR",valor=dataframe[GTR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OVERWR",valor=dataframe[OVERWR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BACKUP",valor=dataframe[BACKUP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPECIAL",valor=dataframe[SPECIAL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LOAD",valor=dataframe[LOAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACGT",valor=dataframe[ACGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TCC",valor=dataframe[TCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UDT",valor=dataframe[UDT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ISSN",valor=dataframe[ISSN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNET",valor=dataframe[RNET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RDPC",valor=dataframe[RDPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RSSN",valor=dataframe[RSSN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LNET",valor=dataframe[LNET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LDPC",valor=dataframe[LDPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LRI",valor=dataframe[LRI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LSSN",valor=dataframe[LSSN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LGTMD",valor=dataframe[LGTMD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LGTMG",valor=dataframe[LGTMG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LPRIO",valor=dataframe[LPRIO][index],separador=";", comillas="")
                        mml.append(mml_command)

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "sccp_subsystems":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              NF - SCCP Data Handling
            # NFI INTERROGATE SCCP DATA OF SIGNALLING POINTS   :   ZNFI:NA1,07A7:A:;
            # NFD DEFINE SCCP FOR SIGNALLING POINT             :   ZNFD:NA1,07A7,4:;
            # NFB ADD SUBSYSTEMS TO SIGNALLING POINTS          :   ZNFB:NA1,07A7:07,MAPV,0,Y:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986355","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SIGNALING_POINT_CODE',
                      'SIGNALING_POINT_NAME', 'SIGNALING_NETWORK',
                      'REPLICATIVE_SIGNALING_NETWORK', 'REPLICATIVE_SIGNALING_POINT_CODE',
                      'REPLICATIVE_MODE', 'SIGNALING_POINT_PARAMETER_SET',
                      'SUBSYSTEM_PARAMETER_SET', 'SUBSYSTEM_NAME', 'SUBSYSTEM_NUMBER',
                      'SUBSYSTEM_STATUS_TEST', 'SCCP_STATE', 'SUBSYSTEM_STATE']

            SIGNALING_POINT_CODE= llaves[2]
            SIGNALING_POINT_NAME= llaves[3]
            SIGNALING_NETWORK= llaves[4]
            REPLICATIVE_SIGNALING_NETWORK= llaves[5]
            REPLICATIVE_SIGNALING_POINT_CODE= llaves[6]
            REPLICATIVE_MODE= llaves[7]
            SIGNALING_POINT_PARAMETER_SET= llaves[8]
            SUBSYSTEM_PARAMETER_SET= llaves[9]
            SUBSYSTEM_NAME= llaves[10]
            SUBSYSTEM_NUMBER= llaves[11]
            SUBSYSTEM_STATUS_TEST= llaves[12]
            SCCP_STATE= llaves[13]
            SUBSYSTEM_STATE= llaves[14]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                spc = ""
                NA = ""

                cont=0
                for index, row in dataframe.iterrows():

                    # NFD DEFINE SCCP FOR SIGNALLING POINT
                    # ZNFD:NA1,07A7,4:;
                    """
                        NFD: [<signalling network> | NA0,NA1,IN0,IN1 def],
                        <signalling point code>,
                        <signalling point parameter set number>:
                        [ <subsystem number>,
                        <subsystem name>,
                        <subsystem parameter set number>,
                        [<subsystem status test> | Y def] ]...;
                    """
                    if str( dataframe[SIGNALING_NETWORK][index]) != NA  or dataframe[SIGNALING_POINT_CODE][index] != spc:
                        spc = dataframe[SIGNALING_POINT_CODE][index]
                        NA = dataframe[SIGNALING_NETWORK][index]
                        mml_command = "ZNFD:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALING_NETWORK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALING_POINT_CODE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALING_POINT_PARAMETER_SET][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_PARAMETER_SET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_STATUS_TEST][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                        # NFI INTERROGATE SCCP DATA OF SIGNALLING POINTS   :
                        # ZNFI:NA1,07A7:A:;
                        """
                            NFI: [<signalling network> | NA0,NA1,IN0,IN1 def ],
                            [<signalling point codes>... | <all> def ]:
                            [ <display mode> | N def ];
                        """
                        if str(dataframe[SIGNALING_POINT_CODE][index]) == spc and  str( dataframe[SIGNALING_NETWORK][index]) == NA:
                            spc = dataframe[SIGNALING_POINT_CODE][index]
                            mml_command_activate = "ZNFI:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SIGNALING_NETWORK][index],separador=",", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SIGNALING_POINT_CODE][index],separador=":A:;", comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1

                    # NFB ADD SUBSYSTEMS TO SIGNALLING POINTS
                    # ZNFB:NA1,07A7:07,MAPV,0,Y:;
                    """
                        NFB: [<signalling network> | NA0,NA1,IN0,IN1 def],
                        <signalling point codes>...:
                        <subsystem number>,
                        [<subsystem name>],
                        <subsystem parameter set number>,
                        [<subsystem status test> | Y def ]:
                    """
                    if str( dataframe[SIGNALING_POINT_CODE][index] ) == spc and dataframe[SUBSYSTEM_NUMBER][index] != '01':
                        mml_command = "ZNFB:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALING_NETWORK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALING_POINT_CODE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_PARAMETER_SET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSYSTEM_STATUS_TEST][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_signalling_route_sets":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #              NR - Signalling Route Set Data Handling
            # NRI INTERROGATE SIGNALLING POINT DATA  :   ZNRI:NA0,3F1A;
            # NRC CREATE SIGNALLING ROUTE SET        :   ZNRC:NA0,3F1A,CPCOS,6,A,N:NA0,070C,STPVE,7:NA0,1FD3,STPBU,7:::;
            ##################################################################################################

            print(colored("Documento MML Commands a usar : DN986437","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SIGNALLING_NETWORK_TYPE',
                      'SIGNALLING_POINT_CODE', 'SIGNALLING_POINT_NAME',
                      'ROUTE_SET_PARAMETER_SET_NUMBER_-PARA-',
                      'ADDITIONAL_ORIGINATING_POINT_CODE_-AOPC-', 'LOAD_SHARING_-LOAD-',
                      'RESTRICTION_STATUS_-REST-',
                      'SIGNALLING_ROUTE_PRIORITY_FOR_AUTHORIZED_STP_MESSAGE_-STPW-',
                      'UNAUTHORIZED_STP_MESSAGE_TREATMENT_-STPT-', 'TRANSFER_NETWORK',
                      'TRANSFER_SPC', 'TRANSFER_SPC_NAME', 'PRIORITY', 'TRANSFER_NETWORK_2',
                      'TRANSFER_SPC_2', 'TRANSFER_SPC_NAME_2', 'PRIORITY_2',
                      'TRANSFER_NETWORK_3', 'TRANSFER_SPC_3', 'TRANSFER_SPC_NAME_3',
                      'PRIORITY_3', 'TRANSFER_NETWORK_4', 'TRANSFER_SPC_4',
                      'TRANSFER_SPC_NAME_4', 'PRIORITY_4', 'SLS_ROTATION',
                      'AA_SCREENING_GROUP_-AASG-', 'AD_SCREENING_GROUP_-ADSG-',
                      'OO_SCREENING_GROUP_-OOSG-', 'OD_SCREENING_GROUP_-ODSG-',
                      'PIGGYBACKING_OF_PROPRIETARY_LOAD_SHARING_DATA_-NALB-'  ]


            SIGNALLING_NETWORK_TYPE= llaves[2]
            SIGNALLING_POINT_CODE= llaves[3]
            SIGNALLING_POINT_NAME= llaves[4]
            PARA = llaves[5]
            AOPC = llaves[6]
            LOAD = llaves[7]
            REST = llaves[8]
            STPW = llaves[9]
            STPT = llaves[10]
            TRANSFER_NETWORK= llaves[11]
            TRANSFER_SPC= llaves[12]
            TRANSFER_SPC_NAME= llaves[13]
            PRIORITY= llaves[14]
            TRANSFER_NETWORK_2= llaves[15]
            TRANSFER_SPC_2= llaves[16]
            TRANSFER_SPC_NAME_2= llaves[17]
            PRIORITY_2= llaves[18]
            TRANSFER_NETWORK_3= llaves[19]
            TRANSFER_SPC_3= llaves[20]
            TRANSFER_SPC_NAME_3= llaves[21]
            PRIORITY_3= llaves[22]
            TRANSFER_NETWORK_4= llaves[23]
            TRANSFER_SPC_4= llaves[24]
            TRANSFER_SPC_NAME_4= llaves[25]
            PRIORITY_4= llaves[26]
            SLS_ROTATION= llaves[27]
            AASG = llaves[28]
            ADSG = llaves[29]
            OOSG = llaves[30]
            ODSG = llaves[31]
            NALB = llaves[32]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                spc = ""

                cont=0
                for index, row in dataframe.iterrows():
                    cont+=1

                    # NRI INTERROGATE SIGNALLING POINT DATA
                    # ZNRI:NA0,3F1A;
                    """
                        NRI: <signalling network>,
                        [ <signalling point codes>... | <all> def ];
                    """
                    if str(dataframe[SIGNALLING_POINT_CODE][index]) != 'nan' :
                        mml_command_activate = "ZNRI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SIGNALLING_NETWORK_TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SIGNALLING_POINT_CODE][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # NRC CREATE SIGNALLING ROUTE SET
                    # ZNRC:NA0,3F1A,CPCOS,6,A,N:NA0,070C,STPVE,7:NA0,1FD3,STPBU,7:::;
                    """
                        NRC: <signalling network>,
                        <signalling point code>,
                        <signalling point name>,
                        [ <parameter set number> | 0 def ],
                        [ <load sharing status> | D def ],
                        [ <restriction status> | N def ]:
                        ( [ <signalling transfer point network> |<signalling network> def ],
                        [ <signalling transfer point code> | <signalling point code> def ],
                        [ <signalling transfer point name> | <signalling point name> def ],
                        <signalling route priority> )... ;
                    """
                    if str( dataframe[SIGNALLING_POINT_CODE][index] ) != 'nan' :
                        mml_command = "ZNRC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_NETWORK_TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_POINT_CODE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SIGNALLING_POINT_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LOAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[REST][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_NETWORK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_SPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_SPC_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIORITY][index],separador=":", comillas="")
                        if str(dataframe[TRANSFER_SPC_2][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_NETWORK][index],separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_SPC_2][index],separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TRANSFER_SPC_NAME_2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PRIORITY_2][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # NRB MODIFY DATA OF SIGNALLING ROUTE SET
                    # ZNRB:NA1,07A7: PARA=4:;
                    """
                        NRB: <signalling network>,
                        [ <signalling point codes>... |<all known SPs> def ]:
                        [ [ PARA = <parameter set number> | 0 def ]
                        AASG = <AA screening group>,
                        ADSG = <AD screening group>,
                        OOSG = <OO screening group>,
                        ODSG = <OD screening group> ];
                    """
                    if str( dataframe[SIGNALLING_POINT_CODE][index] ) != spc :
                        spc = dataframe[SIGNALLING_POINT_CODE][index]
                        mml_command = "ZNRB:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_NETWORK_TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_POINT_CODE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PARA", valor=dataframe[PARA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AASG",valor=dataframe[AASG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADSG",valor=dataframe[ADSG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OOSG",valor=dataframe[OOSG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODSG",valor=dataframe[ODSG][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
