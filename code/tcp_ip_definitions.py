from core import *

class TCP_IP_Definitions(Core):
    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """
        # Hojas pertenecientes a la clase TCP_IP_DEFINITIONS
        hojas =  ['dns_parameters', 'tcp_ip_network_interfaces', 'tcp_ip_parameters', 'tcp_ip_policy_route', 'tcp_ip_static_routes']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        #print(dataframe.keys())
        # Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "dns_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # Directorio antes de ir al nuevo directorio
            # QRJ INTERROGATE DNS PARAMETERS   :    ZQRJ:;
            # QRK CONFIGURE DNS PARAMETERS
            ###############################################################################
            print(colored("Documento MML Commands a usar: DN9828275","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'PRIMARY_DNS_SERVER', 'SECONDARY_DNS_SERVER',
                      'TERTIARY_DNS_SERVER', 'LOCAL_DOMAIN_NAME', 'ADDRESS_TO_SORTLIST',
                      'NETMASK_LENGTH', 'RESOLVER_CACHE', 'ROUND_ROBIN', 'LOOKUP_ORDER',
                      'IP_ADDRESS_FAMILY', 'DOMAIN_CANONICAL_NAME', 'DOMAIN_IP_ADDRESS']

            PRIMARY_DNS_SERVER= llaves[2]
            SECONDARY_DNS_SERVER= llaves[3]
            TERTIARY_DNS_SERVER= llaves[4]
            LOCAL_DOMAIN_NAME= llaves[5]
            ADDRESS_TO_SORTLIST= llaves[6]
            NETMASK_LENGTH= llaves[7]
            RESOLVER_CACHE= llaves[8]
            ROUND_ROBIN= llaves[9]
            LOOKUP_ORDER= llaves[10]
            IP_ADDRESS_FAMILY= llaves[11]
            DOMAIN_CANONICAL_NAME= llaves[12]
            DOMAIN_IP_ADDRESS= llaves[13]


            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont = 0

                for index, row in dataframe.iterrows():

                    # # QRJ INTERROGATE DNS PARAMETERS   :    ZQRJ:;
                    """
                        QRJ;
                    """
                    if str(dataframe["PRIMARY_DNS_SERVER"][index]) != "nan":
                        mml_command_activate = "ZQRJ:;"
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZQRK:,,,,:YES,NO,YES:;
                    """
                        QRK: [ <primary DNS server> | 0.0.0.0 | :: | current def ] ,
                        [ <secondary DNS server> | 0.0.0.0 | :: | current def ] ,
                        [ <tertiary DNS server> | 0.0.0.0 | :: | current def ] ,
                        [ <local domain name> | . | current def ]
                        [ <network sortlist> | 0.0.0.0 | :: | <current> def ] ,
                        [ <netmask sortlist> | 8/16/24 def ] :
                        [ <resolver cache> | <YES> def | <current> def] ,
                        [ <round robin> | <YES> def | <current> def] ,
                        [ <lookup order> | <YES> def | <current> def] ;
                    """
                    if str(dataframe["PRIMARY_DNS_SERVER"][index]) != "nan":
                        mml_command = "ZQRK:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PRIMARY_DNS_SERVER][index], separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SECONDARY_DNS_SERVER][index], separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TERTIARY_DNS_SERVER][index], separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[LOCAL_DOMAIN_NAME][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[RESOLVER_CACHE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ROUND_ROBIN][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[LOOKUP_ORDER][index], separador=",", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CREAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "REVISAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "tcp_ip_network_interfaces":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # QRA CONFIGURE NETWORK INTERFACE:   ZQRA:OMU,0::EL0:1500:UP:;
            # QRN CONFIGURE IP ADDRESS:        ZQRN:OMU,0::EL0,:"169.250.0.250",23,P,I::;
            # QRG REMOVE NETWORK INTERFACE OR IP ADDRESS
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9828275","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_GROUP', 'UNIT_INDEX',
                      'PLUG-IN_UNIT_TYPE', 'PLUG-IN_UNIT_INDEX', 'INTERFACE_NAME',
                      'VLAN_IDENTIFIER', 'PHYSICAL_INTERFACE', 'VLAN_INTERFACE_PRIORITY',
                      'VLAN_CANONICAL_FORMAT_INDICATOR', 'INTERFACE_TYPE_-AA-',
                      'BONDING_SLAVE_1_NETWORK_DEVICE', 'BONDING_SLAVE_2_NETWORK_DEVICE',
                      'BONDING_MAC_ADDRESS', 'REDUNDANT_IP_ADDRESS_INTERFACE_NAME',
                      'IP_ADDRESS', 'NETMASK_LENGTH', 'IP_ADDRESS_TYPE',
                      'IP_ADDRESS_ATTRIBUTE-S-', 'DESTINATION_IP_ADDRESS', 'PRIORITY', 'TAG',
                      'STATE_OF_INTERFACE', 'MAXIMUM_TRANSMISSION_UNIT' ]


            UNIT_TYPE= llaves[2]
            UNIT_GROUP= llaves[3]
            UNIT_INDEX= llaves[4]
            PLUG_IN_UNIT_TYPE = llaves[5]
            PLUG_IN_UNIT_INDEX = llaves[6]
            INTERFACE_NAME= llaves[7]
            VLAN_IDENTIFIER= llaves[8]
            PHYSICAL_INTERFACE= llaves[9]
            VLAN_INTERFACE_PRIORITY= llaves[10]
            VLAN_CANONICAL_FORMAT_INDICATOR= llaves[11]
            AA = llaves[12]
            BONDING_SLAVE_1_NETWORK_DEVICE= llaves[13]
            BONDING_SLAVE_2_NETWORK_DEVICE= llaves[14]
            BONDING_MAC_ADDRESS= llaves[15]
            REDUNDANT_IP_ADDRESS_INTERFACE_NAME= llaves[16]
            IP_ADDRESS= llaves[17]
            NETMASK_LENGTH= llaves[18]
            IP_ADDRESS_TYPE= llaves[19]
            IP_ADDRESS_ATTRIBUTE = llaves[20]
            DESTINATION_IP_ADDRESS= llaves[21]
            PRIORITY= llaves[22]
            TAG= llaves[23]
            STATE_OF_INTERFACE= llaves[24]
            MAXIMUM_TRANSMISSION_UNIT= llaves[25]

            # Elementos involucrados: CHU CMM GISU IPDU OMU STU VLRU VSA

            if accion == "CREATE":
                mml = []
                mml_activate = []

                mml_command_activate = "ZQRA:"
                cont=0

                for index, row in dataframe.iterrows():

                    # El elemento debe tener IP para crear el comando ZQRN
                    # QRN CONFIGURE IP ADDRESS:
                    # ZQRN:OMU,0::EL0,:"169.250.0.250",23,P,I::;
                    """
                        QRN: <unit type>, [<unit index> | <unit group> , <unit index>]:

                        [<plug-in unit type>, <plug-in unit index>]:

                        <interface name>, [<redundant ip address interface name>]:
                        <IP address>, [ <IPv4 netmask length> | 8/16/24 def |
                        <IPv6 prefix length> | <64> def ],
                        [[IP address type <L> | <P> | <L> def ] ,
                        [<attributes <V> | <I> | <D> | <M> | <C>]]:
                        [ <destination IP address> ];
                    """
                    if dataframe[UNIT_TYPE][index] in ["OMU","CHU", "CMM", "GISU", "IPDU", "STU", "VLRU", "VSA"] and str(dataframe[IP_ADDRESS][index]) != "nan":
                        mml_command = "ZQRN:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[UNIT_TYPE][index], separador=",", comillas="")
                        if str(dataframe[UNIT_GROUP][index]) != "nan" and str(dataframe[UNIT_TYPE][index]) in ["CHU", "VLRU"] :
                            mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[UNIT_GROUP][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[UNIT_INDEX][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[PLUG_IN_UNIT_TYPE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[PLUG_IN_UNIT_INDEX][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[INTERFACE_NAME][index], separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[IP_ADDRESS][index], separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[NETMASK_LENGTH][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[IP_ADDRESS_TYPE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[IP_ADDRESS_ATTRIBUTE][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor= dataframe[DESTINATION_IP_ADDRESS][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # El elemento debe tener IP para crear el comando ZQRN
                    # # QRA CONFIGURE NETWORK INTERFACE:
                    # ZQRA:OMU,0::EL0:1500:UP:;
                    """
                        QRA: <unit type>,[<unit index>|<unit group>,<unit index>]:
                        [<plug-in unit type>, <plug-in unit index>]:<interface name>,
                        [<VLAN vid>,<physical interface>, [<pri>| 0 def >, <cfi>| 0 def>]] |
                        [<AA U> | <AA N> | <N def>]] |[<slave1> | el0 def], [<slave2> | el1
                        def],
                        [<mac> | <system generated> def]], [<fmac_mode> | 0 def]]:
                        [<maximum transmission unit> | <interface default> def ]:
                        [<administrative state> | <current> def];
                    """
                    if dataframe[UNIT_TYPE][index] in ["OMU","CHU", "CMM", "GISU", "IPDU", "STU", "VLRU", "VSA"] and str(dataframe[IP_ADDRESS][index]) != "nan":
                        mml_command_activate = "ZQRA:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[UNIT_TYPE][index], separador=",", comillas="")
                        if str(dataframe[UNIT_GROUP][index]) != "nan" and str(dataframe[UNIT_TYPE][index]) in ["CHU", "VLRU"] :
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[UNIT_GROUP][index], separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[UNIT_INDEX][index], separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[PLUG_IN_UNIT_TYPE][index], separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[PLUG_IN_UNIT_INDEX][index], separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[INTERFACE_NAME][index], separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[AA][index], separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[MAXIMUM_TRANSMISSION_UNIT][index], separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[STATE_OF_INTERFACE][index], separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CREAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "ACTIVAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "tcp_ip_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # QRH INTERROGATE TCP/IP PARAMETERS: ZQRH:IPDU,3;
            # QRT CONFIGURE TCP/IP PARAMETERS:   ZQRT:IPDU,10::IPF=YES,TTL=64,SNL=YES,IAA=YES,HLIM=64,IPSP=ENA,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9828275","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_GROUP', 'UNIT_INDEX',
                      'HOST_NAME_-HOST-', 'IP_FORWARDING_-IPF-', 'IP_TIME_TO_LIVE_-TTL-',
                      'LOCAL_SUBNETS_-SNL-', 'INVERSE_ATM_ARP_-IAA-', 'HOP_LIMIT_-HLIM-', 'IPSP']

            UNIT_TYPE= llaves[2]
            UNIT_GROUP= llaves[3]
            UNIT_INDEX= llaves[4]
            HOST = llaves[5]
            IPF = llaves[6]
            TTL = llaves[7]
            SNL = llaves[8]
            IAA = llaves[9]
            HLIM = llaves[10]
            IPSP= llaves[11]

            # Elementos involucrados: CHU CMM GISU IPDU OMU STU VLRU VSA

            if accion == "CREATE":
                mml = []
                mml_activate = []
                mml_command = "ZQRT:"

                cont=0

                for index, row in dataframe.iterrows():


                    # QRH INTERROGATE TCP/IP PARAMETERS:
                    # ZQRH:IPDU,3;
                    """
                        QRH: [ <unit type>, [ <unit index> | [ <unit group> , <unit index> ] ]:
                        [<plug-in unit type>, [ <plug-in unit index>] ] ] |
                        <interrogate all TCP/IP Stack specific parameters of all units> def;
                    """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command_activate = "ZQRH:"
                        mml_command_activate= Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        if dataframe[UNIT_GROUP][index] != "nan":
                            mml_command_activate = Core.formar_mml(mml_command_activate, valor=dataframe[UNIT_GROUP][index],separador=",",parametro="",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, valor=dataframe[UNIT_INDEX][index],separador=";",parametro="",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # QRT CONFIGURE TCP/IP PARAMETERS:
                    # ZQRT:IPDU,10::IPF=YES,TTL=64,SNL=YES,IAA=YES,HLIM=64,IPSP=ENA,:;
                    """
                       For LinDX unit:
                        QRT: <unit type>, [ <unit index> | [ <unit group> , <unit index> ] ]:
                        [<plug-in unit type>, <plug-in unit index>]:

                        ( [ HOST = <host name> | . | <current> def ],
                        [ IPF = <IP forwarding> | NO def if configured first time ],
                        [ TTL = <IP TTL> | 64 def if configured first time ],
                        [ SNL = <subnets are local> | YES def if configured first time ],
                        [ IAA = <InATMARP> | YES def if configured first time ]
                        [ HLIM = <hoplimit> | 64 def if configured first time ]
                        [ IPSP = <IP scope policy> | ENABLED def if configured first time] );
                    """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command = "ZQRT:"
                        mml_command= Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        if dataframe[UNIT_GROUP][index] != "nan":
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_GROUP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_INDEX][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HOST",valor=dataframe[HOST][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPF",valor=dataframe[IPF][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TTL",valor=dataframe[TTL][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SNL",valor=dataframe[SNL][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IAA",valor=dataframe[IAA][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HLIM",valor=dataframe[HLIM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPSP",valor=dataframe[IPSP][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CONFIGURAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "INTERROGAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "tcp_ip_policy_route":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # QK1 CREATE POLICY ROUTE: ZQK1:IPDU,7::SRCNET:"10.61.159.64",26:"10.41.119.190":LOG:;
            # QKQ INTERROGATE POLICY ROUTE: ZQKQ:IPDU;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99575828","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_GROUP', 'UNIT_INDEX',
                      'ROUTE_NUMBER', 'PLUG-IN_UNIT_TYPE', 'PLUG-IN_UNIT_INDEX',
                      'POLICY_TYPE', 'SOURCE_IP_ADDRESS', 'NETMASK_LENGTH',
                      'GATEWAY_IP_ADDRESS', 'ROUTE_TYPE']

            UNIT_TYPE= llaves[2]
            UNIT_GROUP= llaves[3]
            UNIT_INDEX= llaves[4]
            ROUTE_NUMBER= llaves[5]
            PLUG = llaves[6]
            PLUG = llaves[7]
            POLICY_TYPE= llaves[8]
            SOURCE_IP_ADDRESS= llaves[9]
            NETMASK_LENGTH= llaves[10]
            GATEWAY_IP_ADDRESS= llaves[11]
            ROUTE_TYPE= llaves[12]


            # Elementos involucrados: CHU CMM GISU IPDU OMU STU VLRU VSA

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # QKQ INTERROGATE POLICY ROUTE:
                    #ZQKQ:IPDU,5;
                    """
                        QKQ:[<unit type>, [ <unit index...>] | <interrogate all routes of all units>
                        def ]:<plug-in unit type>, <plug-in unit index>;
                        [ <route type> | <interrogate the default gateways of both route types>
                        def ];
                    """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command_activate = "ZQKQ:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[UNIT_INDEX][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # QK1 CREATE POLICY ROUTE:
                    # ZQK1:IPDU,7::SRCNET:"10.61.159.64",26:"10.41.119.190":LOG:;
                    """
                        QK1: <unit type>, [ <unit index...> | [ <unit group>, <unit index...> ] ]:
                        <plug-in unit type>, <plug-in unit index>:<policy type>:
                        <source IP address>, <netmask length>:
                        [ <gateway IP address> ]:
                        [ <route type> | PHY def ];
                                            """
                    if dataframe[UNIT_TYPE][index] in ["IPDU"] :
                        mml_command = "ZQK1:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_INDEX][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[POLICY_TYPE][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SOURCE_IP_ADDRESS][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NETMASK_LENGTH][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[GATEWAY_IP_ADDRESS][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[ROUTE_TYPE][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CONFIGURAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "INTERROGAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "tcp_ip_static_routes":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # QKO INTERROGATE LOCAL IP ADDRESS BASED DEFAULT GATEWAYS
            # QKC CREATE STATIC ROUTE: ZQKC:CHU,0,0:::"10.61.158.158":LOG:;
            # QKM CREATE LOCAL IP ADDRESS BASED DEFAULT GATEWAY: ZQKM:OMU,0::"10.66.27.66":"10.66.27.78":PHY:;
            # QK1 CREATE POLICY ROUTE: ZQK1:IPDU,7::SRCNET:"10.61.159.64",26:"10.41.119.190":LOG:;
            # QKB INTERROGATE STATIC ROUTES  :
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99575828","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_GROUP', 'UNIT_INDEX',
                      'PLUG-IN_UNIT_TYPE', 'PLUG-IN_UNIT_INDEX', 'SOURCE_IP_ADDRESS',
                      'DESTINATION_IP_ADDRESS', 'NETMASK_LENGTH', 'GATEWAY_IP_ADDRESS',
                      'ROUTE_TYPE', 'NBR', 'POLICY TYPE']

            UNIT_TYPE= llaves[2]
            UNIT_GROUP= llaves[3]
            UNIT_INDEX= llaves[4]
            PLUG_IN_UNIT_TYPE = llaves[5]
            PLUG_IN_UNIT_INDEX = llaves[6]
            SOURCE_IP_ADDRESS= llaves[7]
            DESTINATION_IP_ADDRESS= llaves[8]
            NETMASK_LENGTH= llaves[9]
            GATEWAY_IP_ADDRESS= llaves[10]
            ROUTE_TYPE= llaves[11]
            NBR= llaves[12]
            POLICY_TYPE= llaves[13]

            # Elementos involucrados: CHU CMM GISU IPDU OMU STU VLRU VSA

            if accion == "CREATE":
                mml = []
                mml_activate = []
                cont=0

                for index, row in dataframe.iterrows():

                    # QKO INTERROGATE LOCAL IP ADDRESS BASED DEFAULT GATEWAYS
                    """
                        QKO: [ <unit type>, [ <unit index...> ] | <interrogate all routes of all
                        units> def ]:
                        <plug-in unit type>, <plug-in unit index>:
                        [ <route type> | <interrogate the default gateways of both route types>
                        def ];
                    """
                    if dataframe[UNIT_TYPE][index] in [ "OMU", "IPDU", "CHU", "STU", "GISU" ] :
                        mml_command_activate = "ZQKO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[PLUG_IN_UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[PLUG_IN_UNIT_INDEX][index],separador=":",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[ROUTE_TYPE][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # QKM CREATE LOCAL IP ADDRESS BASED DEFAULT GATEWAY:
                    # ZQKM:OMU,0::"10.66.27.66":"10.66.27.78":PHY:;
                    """
                        QKM: <unit type>, [ <unit index...> | [ <unit group>, <unit index...> ] ]:
                        <plug-in unit type>, <plug-in unit index>:
                        [ <source IP address> ] :
                        [ <gateway IP address> ]:
                        [ <route type> | PHY def ];
                                            """
                    if str(dataframe[UNIT_TYPE][index]) in [ "OMU", "IPDU", "CHU", "STU", "GISU" ] :
                        mml_command = "ZQKM:"
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        if str(dataframe[UNIT_GROUP][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[UNIT_GROUP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[PLUG_IN_UNIT_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[PLUG_IN_UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[SOURCE_IP_ADDRESS][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[GATEWAY_IP_ADDRESS][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[ROUTE_TYPE][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # QK1 CREATE POLICY ROUTE:
                    # ZQK1:IPDU,7::SRCNET:"10.61.159.64",26:"10.41.119.190":LOG:;
                    """
                        QK1: <unit type>, [ <unit index...> | [ <unit group>, <unit index...> ] ]:
                        <plug-in unit type>, <plug-in unit index>:<policy type>:
                        <source IP address>, <netmask length>:
                        [ <gateway IP address> ]:
                        [ <route type> | PHY def ];
                    """
                    if dataframe[POLICY_TYPE][index] == "SRCNET" and dataframe[UNIT_TYPE][index] == "IPDU":
                        mml_command = "ZQK1:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[UNIT_TYPE][index], separador=",", comillas="")
                        if str(dataframe[UNIT_GROUP][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[UNIT_GROUP][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[PLUG_IN_UNIT_TYPE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[PLUG_IN_UNIT_INDEX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[POLICY_TYPE][index],separador=":",comillas="")
                        if len(dataframe[SOURCE_IP_ADDRESS][index].split("/")) == 2:
                            SOURCE_IP_ADDRESS2, NETMASK_LENGTH2 = dataframe[SOURCE_IP_ADDRESS][index].split("/")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=SOURCE_IP_ADDRESS2, separador=",",comillas="\"")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=NETMASK_LENGTH2,separador=":",comillas="")
                        if len(dataframe[SOURCE_IP_ADDRESS][index].split("/")) == 1:
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SOURCE_IP_ADDRESS][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NETMASK_LENGTH][index],separador=":",comillas="")

                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[GATEWAY_IP_ADDRESS][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command,parametro="",valor=dataframe[ROUTE_TYPE][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # QKB INTERROGATE STATIC ROUTES
                    """
                        QKB: [ <unit type>, [ <unit index...> ] | <interrogate all routes of all
                        units> def ]:
                        <plug-in unit type>, <plug-in unit index>:
                        [ <destination IP address>, <netmask length> |
                        <interrogate the routes of all destination IP addresses> def ]:
                        [ <gateway IP address> |
                        <interrogate the routes of all gateway IP addresses> def ]:
                        [ <route type> | <interrogate the routes of both route types> def ]:
                        [ <display level ALL | ACTIVE> | <ACTIVE def> ];
                    """
                    if str(dataframe[POLICY_TYPE][index]) == "SRCNET" and str(dataframe[UNIT_TYPE][index]) == "IPDU":
                        mml_command_activate = "ZQKB:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[UNIT_INDEX][index],separador=":",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[PLUG_IN_UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[PLUG_IN_UNIT_INDEX][index],separador=":",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[DESTINATION_IP_ADDRESS][index],separador=",",comillas="\"")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[GATEWAY_IP_ADDRESS][index], separador=":", comillas="\"")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="",valor=dataframe[ROUTE_TYPE][index],separador=":;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CONFIGURAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "INTERROGAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
