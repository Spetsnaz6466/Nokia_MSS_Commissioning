from core import *

class Cellular_Network(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['bssap_parameters', 'bts_and_sac_definition', 'lac_definition',
                 'network_location_areas', 'ranap_timers', 'rnc_amr_mode_sets', 'rnc_version_information']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        if hoja == 'bssap_parameters':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion=['F','P','T'], key= 4, df_version= df_version)
        elif hoja == 'ranap_timers':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion=['TIM', 'PAR'], key= 3, df_version=df_version)
        elif hoja == 'rnc_version_information':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion=['R99', 'R4', 'R5'], key= 2, df_version= df_version)
        else:
            dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "bssap_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                 ED - Cellular Network Controller Handling
            # EDB OUTPUT INFORMATION ON BSSAP VERSION:     ZEDB:VER=0:ALL;
            # EDT MODIFY INFORMATION ON BSSAP VERSION:     ZEDT:VER=0:F,1,1:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985789","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'BSSAP_VERSION', 'NAME_OF_BSSAP_VERSION',
                      'PARAMETER_TYPE', 'PARAMETER_INDEX', 'PARAMETER_VALUE']

            VER  = llaves[2]
            VERNAME = llaves[3]
            TYPE   = llaves[4]
            INDEX      = llaves[5]
            VALUE      = llaves[6]


            if accion == "CREATE":
                mml = []
                mml_activate = []


                clase = ""
                cont=0
                for index, row in dataframe.iterrows():

                    # EDB OUTPUT INFORMATION ON BSSAP VERSION:
                    # ZEDB:VER=0:ALL;
                    """
                        EDB: [ VER=<BSSAP version>... |
                        VERNAME=<name of BSSAP version>... ] |
                        [ [ TYPE=<object type | BSC def> ],
                        NAME=<object name>... |
                        NO=<object number>... |
                        <all VER> def ]:
                        [ <information group | ALL> def ];
                    """
                    if str(dataframe[VER][index]) != "nan" and clase !=str(dataframe[VER][index]):
                        clase = str(dataframe[VER][index])
                        mml_command_activate = "ZEDB:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="VER",valor=dataframe[VER][index],separador=":ALL;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # EDT MODIFY INFORMATION ON BSSAP VERSION:
                    # ZEDT:VER=0:F,1,1:;
                    """
                        EDT: ( VER=<BSSAP version>... |
                        VERNAME=<name of BSSAP version>... ):
                        <parameter type>,
                        <parameter index>,
                        <parameter value>;
                    """
                    if str(dataframe[VER][index]) != "nan":
                        mml_command = "ZEDT:"
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VERNAME",valor=dataframe[VERNAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INDEX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[VALUE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "bts_and_sac_definition":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #               EP - BTS and SA Handling in MSC and MSS
            # EPO OUTPUT BTS OR SERVICE AREA DATA:         ZEPO:TYPE=SA,NO=65534;
            # EPC CREATE BTS OR SERVICE AREA:              ZEPC:TYPE=SA,NAME=AUXSACDEF,NO=65534:LANAME=AUXLACDEF,;
            # EPR MODIFY BTS OR SERVICE AREA PARAMETERS:   ZEPR:TYPE=SA,NAME=AUXSACDEF:EU=Y,ESRK=1,NONCAS=F;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985823","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'OBJECT_TYPE_-TYPE-', 'OBJECT_NAME_-NAME-',
                      'OBJECT_NUMBER_-NO-', 'LOCATION_AREA_NAME_-LANAME-',
                      'LOCATION_AREA_CODE_-LAC-', 'MOBILE_COUNTRY_CODE_-MCC-',
                      'MOBILE_NETWORK_CODE_-MNC-', 'CELL_IDENTITY_-CI-',
                      'SERVICE_AREA_CODE_-SAC-', 'CELL_BAND_-BAND-',
                      'LOCAL_AREA_DIALING_CODE_-LAD-', 'CHARGING_AREA_CODE_-CA-',
                      'SUPPLEMENTARY_CHARGING_AREA_CODES_-SCA-', 'NO_NCAS_SUPPORT_-NONCAS-',
                      'POSITION_DETERMINATION_TIMER_-POST-', 'ESRK_USAGE_-EU-',
                      'ESRK_RANGE_INDEX_-ESRK-', 'CELL_BASED_QOS_FOR_LCS_-CQOS-',
                      'PARAMETER_SET_-PSET-', 'GMLC_INDEX_FOR_EMERGENCY_SERVICES_-ESGMLC-',
                      'NEW_OBJECT_NUMBER_-NEWNO-', 'ESRK_REQUESTED_FROM_GMLC_-ERGMLC-',
                      'NO_POSITIONING_PROCEDURE_INITIATED_-NOPOS-',
                      'REFERENCE_OBJECT_NAME_-RNAME-', 'REFERENCE_OBJECT_NUMBER_-RNO-',
                      'LOCATION_NUMBER_OF_CELL_-CLN-', 'TYPE_OF_LOCATION_NUMBER_-TON-',
                      'NUMBERING_PLAN_IDENTIFICATION_-NPI-', 'NUMBER_PRESENTATION_STATUS_-PRES-',
                      'INTERNAL_NETWORK_NUMBER_INDICATOR_-INN-', 'BSC_NAME_-BSCNAME-',
                      'BSC-MGW_NUMBER_-BSCNO-MGWNBR-', 'SERVICE_AREA_NUMBER_-SA-',
                      'SERVICE_AREA_NAME_-SANAME-', 'ROUTING_ZONE_-RZ-', 'TARIFF_AREA_-TA-',
                      'DOWNLINK_DTX_DISABLED_BY_MSC_-DTX-', 'CELL_DEPENDENT_ROUTING_-CDR-',
                      'CELL_TEST_STATE_-TE-', 'VIRTUAL_MSC_ADDRESS_INDEX_-VMSC-',
                      'VIRTUAL_VLR_ADDRESS_INDEX_-VVLR-', 'NUMBER_SCREENING_STATUS_-SCREEN-'  ]

            TYPE = llaves[2]
            NAME = llaves[3]
            NO = llaves[4]
            LANAME = llaves[5]
            LAC = llaves[6]
            MCC = llaves[7]
            MNC = llaves[8]
            CI = llaves[9]
            SAC = llaves[10]
            BAND = llaves[11]
            LAD = llaves[12]
            CA = llaves[13]
            SCA = llaves[14]
            NONCAS = llaves[15]
            POST = llaves[16]
            EU = llaves[17]
            ESRK = llaves[18]
            CQOS = llaves[19]
            PSET = llaves[20]
            ESGMLC = llaves[21]
            NEWNO = llaves[22]
            ERGMLC = llaves[23]
            NOPOS = llaves[24]
            RNAME = llaves[25]
            RNO = llaves[26]
            CLN = llaves[27]
            TON = llaves[28]
            NPI = llaves[29]
            PRES = llaves[30]
            INN = llaves[31]
            BSCNAME = llaves[32]
            MGWNBR = llaves[33]
            SA = llaves[34]
            SANAME = llaves[35]
            RZ = llaves[36]
            TA = llaves[37]
            DTX = llaves[38]
            CDR = llaves[39]
            TE = llaves[40]
            VMSC = llaves[41]
            VVLR = llaves[42]
            SCREEN = llaves[43]


            if accion == "CREATE":
                mml = []
                mml_activate = []


                clase = ""
                cont=0
                for index, row in dataframe.iterrows():

                    # EPO OUTPUT BTS OR SERVICE AREA DATA:
                    # ZEPO:TYPE=SA,NO=65534;
                    """
                        EPO: [TYPE=<object type | BTS def>],
                        [[ NAME=<object name>... |
                        NO=<object number>... |
                        LAC=<location area code>,
                        [MCC=<mobile country code> <option>,
                        MNC=<mobile network code> <option>] |
                        CI=<cell identity>...,
                        SAC=<service area code>... <option> ]|
                        <all> def ]:
                        [ <data group> |
                        <ALL> def ];
                    """
                    if str(dataframe[TYPE][index]) != "nan" :
                        mml_command_activate = "ZEPO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NO",valor=dataframe[NO][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MNC",valor=dataframe[MNC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CI",valor=dataframe[CI][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SAC",valor=dataframe[SAC][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # EPC CREATE BTS OR SERVICE AREA:
                    # ZEPC:TYPE=SA,NAME=AUXSACDEF,NO=65534:LANAME=AUXLACDEF,;
                    """
                        EPC:[TYPE=<object type | BTS def>],
                        NAME=<object name>,
                        NO=<object number>:
                        ( LANAME=<location area name> |
                        LAC=<location area code>,
                        [MCC=<mobile country code> <option>,
                        MNC=<mobile network code> <option>] ),
                        [ CI=<cell identity | object number def> |
                        SAC=<service area code | object number def> <option> |
                        BAND=<cell band> <option> |
                        LAD=<local area dialling code> <option> |
                        CA=<charging area code> <option> |
                        SCA=<supplementary charging area codes> <option> |
                        NONCAS=<T|F def> <option> |
                        POST=<Position determination timer | 0 def> <option> |
                        EU=<Y|N def> <option> |
                        ESRK=<ESRK range index | 0 def> <option> |
                        CQOS=<Cell based QOS for LCS | N def> <option> |
                        PSET=<parameter set | N def> <option> |
                        ERGMLC=<ESRK requested from GMLC | N def> <option> |
                        NOPOS=<no positioning procedure initiated | F def> <option> |
                        ESGMLC=<GMLC index for emergency services | 0 def> <option> ]...:
                        [ RNAME=<reference BTS or service area name> |
                        RNO=<reference BTS or service area number> ]:
                        [ CLN=<location number> <option> |
                        TON=<type of location number> <option> |
                        NPI=<numbering plan identification | ISDN def> <option> |
                        PRES=<number presentation status | R def> <option> |
                        INN=<internal network number indicator | N def> <option> ]...;
                    """
                    if str(dataframe[TYPE][index]) != "nan":
                        mml_command = "ZEPC:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NO",valor=dataframe[NO][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LANAME",valor=dataframe[LANAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CI",valor=dataframe[CI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAC",valor=dataframe[SAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BAND",valor=dataframe[BAND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAD",valor=dataframe[LAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CA",valor=dataframe[CA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCA",valor=dataframe[SCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NONCAS",valor=dataframe[NONCAS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="POST",valor=dataframe[POST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EU",valor=dataframe[EU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESRK",valor=dataframe[ESRK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CQOS",valor=dataframe[CQOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PSET",valor=dataframe[PSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ERGMLC",valor=dataframe[ERGMLC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOPOS",valor=dataframe[NOPOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESGMLC",valor=dataframe[ESGMLC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNAME",valor=dataframe[RNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNO",valor=dataframe[RNO][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLN",valor=dataframe[CLN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NPI",valor=dataframe[NPI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRES",valor=dataframe[PRES][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INN",valor=dataframe[INN][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # EPR MODIFY BTS OR SERVICE AREA PARAMETERS:
                    # ZEPR:TYPE=SA,NAME=AUXSACDEF:EU=Y,ESRK=1,NONCAS=F;
                    """
                        EPR: [ TYPE=<object type | BTS def> ],
                        ( NAME=<object name>... |
                        NO=<object number>... ):
                        [ RZ=<routing zone> |
                        TA=<tariff area> |
                        DTX=<downlink DTX disabled by MSC> |
                        CDR=<cell dependent routing> <option> |
                        BAND=<cell band> <option> |
                        TE=<cell test state> |
                        LAD=<local area dialling code> <option> |
                        CA=<charging area code> <option> |
                        SCA=<supplementary charging area codes> <option> |
                        NONCAS=<T|F> <option> |
                        POST=<Position determination timer> <option> |
                        EU=<Y|N> <option> |
                        ESRK=<ESRK range index> <option> |
                        CQOS=<Cell based QOS for LCS> <option> |
                        PSET=<parameter set> <option> |
                        ERGMLC=<ESRK requested from GMLC> <option> |
                        NOPOS=<no positioning procedure initiated> <option> |
                        ESGMLC=<GMLC index for emergency services> <option> |
                        NEWNO=<new object number> <option> ]...:
                        [ CLN=<location number of cell> <option> |
                        TON=<type of location number> <option> |
                        NPI=<numbering plan identification> <option> |
                        PRES=<number presentation status> <option> |
                        INN=<internal network number indicator> <option> ]...;
                    """
                    if str(dataframe[TYPE][index]) != "nan":
                        mml_command = "ZEPR:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NO",valor=dataframe[NO][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RZ",valor=dataframe[RZ][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TA",valor=dataframe[TA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DTX",valor=dataframe[DTX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDR",valor=dataframe[CDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BAND",valor=dataframe[BAND][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TE",valor=dataframe[TE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAD",valor=dataframe[LAD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CA",valor=dataframe[CA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCA",valor=dataframe[SCA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NONCAS",valor=dataframe[NONCAS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="POST",valor=dataframe[POST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EU",valor=dataframe[EU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESRK",valor=dataframe[ESRK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CQOS",valor=dataframe[CQOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PSET",valor=dataframe[PSET][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ERGMLC",valor=dataframe[ERGMLC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NOPOS",valor=dataframe[NOPOS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESGMLC",valor=dataframe[ESGMLC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NEWNO",valor=dataframe[NEWNO][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CLN",valor=dataframe[CLN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TON",valor=dataframe[TON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NPI",valor=dataframe[NPI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PRES",valor=dataframe[PRES][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INN",valor=dataframe[INN][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont




        if hoja == 'lac_definition':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # EL - Location Area Handling
            # ELO OUTPUT LOCATION AREA DATA   :  ZELO:NAME=AUXLACDEF:;
            # ELC CREATE LOCATION AREA        :  ZELC:NAME=AUXLACDEF,LAC=65533,MCC=732,MNC=101,:::
            # ELP MODIFY REPAGING PARAMETERS  :  ZELP:NAME=AUXLACDEF:AT=1,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985808","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'LOCATION_AREA_NAME_-NAME-', 'LOCATION_AREA_CODE_-LAC-', 'MOBILE_COUNTRY_CODE_-MCC-',
                      'MOBILE_NETWORK_CODE_-MNC-', 'REFERENCE_LAC_NAME_-RNAME-', 'REFERENCE_LAC_NUMBER_-RLAC-',
                      'IDENTICAL_LAC_SWITCH_PARAMETER_-ILS-', 'ALLOWED_MNC_IN_NATIONAL_ROAMING_-MNC-', 'MSRN_GROUP_-RNGP-',
                      'DAYLIGHT_SAVING_-DSAV-', 'TIME_ZONE_DIRECTION_-TZDIR-', 'TIMEZONE_-TZ-', 'VIRTUAL_MSC_ADDRESS_INDEX_-VMSC-',
                      'VIRTUAL_VLR_ADDRESS_INDEX_-VVLR-', 'HYPO-LAC_PAGING_-HYPO-', 'PAGING_PREVENTION_-PPREV-',
                      'HANDOVER_NUMBER_RANGE_INDEX_-HONLA-',  'EQUIVALENT_PLMN_INDEX_FOR_LA_-EQPLMN-', 'REPAGING_ATTEMPTS_-AT-',
                      'REPAGING_INTERVAL_TIMER_1_-INT-', 'REPAGING_INTERVAL_TIMER_2_-INT2-', 'REPAGING_INTERVAL_TIMER_3_-INT3-',
                      'FSM_REPAGING_ATTEMPTS_-FAT-', 'FSM_REPAGING_INTERVAL_TIMER_1_-FINT-',
                      'FSM_REPAGING_INTERVAL_TIMER_2_-FINT2-', 'FSM_REPAGING_INTERVAL_TIMER_3_-FINT3-', 'PSI_REPAGING_ATTEMPTS_-PAT-',
                      'PSI_REPAGING_INTERVAL_TIMER_1_-PINT-', 'PSI_REPAGING_INTERVAL_TIMER_2_-PINT2-',
                      'PSI_REPAGING_INTERVAL_TIMER_3_-PINT3-', 'EMLPP_PREVENTATION_FOR_HO_-EMLPP-', 'DEDICATED_RNC_PAGING_-DRP-',
                      'FULL_NETWORK_NAME_-FLNAME-', 'ADD_COUNTRY_INITIALS_TO_FLNAME_-CIFN-',  'SHORT_NETWORK_NAME_-SHNAME-',
                      'ADD_COUNTRY_INITIALS_TO_SHNAME_-CISN-',  'INCLUDE_IN_POOL_CONCEPT_-INC-'  ]

            NAME = llaves[2]
            LAC = llaves[3]
            MCC = llaves[4]
            MNC = llaves[5]
            RNAME = llaves[6]
            RLAC = llaves[7]
            ILS = llaves[8]
            MNC = llaves[9]
            RNGP = llaves[10]
            DSAV = llaves[11]
            TZDIR = llaves[12]
            TZ = llaves[13]
            VMSC = llaves[14]
            VVLR = llaves[15]
            HYPO = llaves[16]
            PPREV = llaves[17]
            HONLA = llaves[18]
            EQPLMN = llaves[19]
            AT = llaves[20]
            INT = llaves[21]
            INT2 = llaves[22]
            INT3 = llaves[23]
            FAT = llaves[24]
            FINT = llaves[25]
            FINT2 = llaves[26]
            FINT3 = llaves[27]
            PAT = llaves[28]
            PINT = llaves[29]
            PINT2 = llaves[30]
            PINT3 = llaves[31]
            EMLPP = llaves[32]
            DRP = llaves[33]
            FLNAME = llaves[34]
            CIFN = llaves[35]
            SHNAME = llaves[36]
            CISN = llaves[37]
            INC = llaves[38]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # ELO OUTPUT LOCATION AREA DATA
                    # ZELO:NAME=AUXLACDEF:;
                    """
                        ELO:[NAME = <location area name>... |
                        LAC = <location area code>... ,
                        [[MCC = <mobile country code>,
                        MNC = <mobile network code>] <option>] | <all> def]:
                        [RT = <relation type> | NONE def,
                        INCSEL = <include in pool concept selector> <option> | A def];
                    """
                    if str(dataframe[NAME][index]) != "nan" :
                        mml_command_activate = "ZELO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MNC",valor=dataframe[MNC][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ELC CREATE LOCATION AREA
                    # ZELC:NAME=AUXLACDEF,LAC=65533,MCC=732,MNC=101,:::
                    """
                        ELC:NAME = <location area name>,
                        LAC = <location area code>,
                        [[MCC = <mobile country code>,
                        MNC = <mobile network code> | <own MCC and MNC> def] <option>]:
                        [RNAME = <reference location area name> |
                        RLAC = <reference location area code> | <default parameter values>
                        def]:
                        [ILS = <identical lac switch> | N def];
                    """
                    if str(dataframe[NAME][index]) != "nan":
                        mml_command = "ZELC:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNAME",valor=dataframe[RNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RLAC",valor=dataframe[RLAC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ILS",valor=dataframe[ILS][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1


                    # ELP MODIFY REPAGING PARAMETERS
                    # ZELP:NAME=AUXLACDEF:AT=1,:;
                    """
                        ELP:(NAME = <location area name>... |
                        LAC = <location area code>...),
                        [[MCC = <mobile country code>,
                        MNC = <mobile network code> | <own MCC and MNC> def] <option>]:

                        [AT = <repaging attempts>,
                        INT = <repaging interval timer 1>,
                        INT2 = <repaging interval timer 2> <option>,
                        INT3 = <repaging interval timer 3> <option>]... :

                        [FAT = <FSM repaging attempts>,
                        FINT = <FSM repaging interval timer 1>,
                        FINT2 = <FSM repaging interval timer 2>,
                        FINT3 = <FSM repaging interval timer 3>]... <option> :
                        [PAT = <PSI repaging attempts>,
                        PINT = <PSI repaging interval timer 1>,
                        PINT2 = <PSI repaging interval timer 2>,
                        PINT3 = <PSI repaging interval timer 3> ]... <option>;
                    """
                    if str(dataframe[NAME][index]) != "nan":
                        mml_command = "ZELP:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AT",valor=dataframe[AT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT",valor=dataframe[INT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT2",valor=dataframe[INT2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT3",valor=dataframe[INT3][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FAT",valor=dataframe[FAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FINT",valor=dataframe[FINT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FINT2",valor=dataframe[FINT2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FINT3",valor=dataframe[FINT3][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PAT",valor=dataframe[PAT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PINT",valor=dataframe[PINT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PINT2",valor=dataframe[PINT2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PINT3",valor=dataframe[PINT3][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1



                    # ELE MODIFY LOCATION AREA PARAMETERS
                    # ZELE:NAME=AUXLACDEF,LAC=65533,MCC=732,:RNGP=0,,,:,,,:,,,,,,,;
                    """
                        ELE:(NAME = <location area name>... |
                        LAC = <location area code>...),
                        [[MCC = <mobile country code>,
                        MNC = <mobile network code> | <own MCC and MNC> def] <option>]:
                        (RNGP = <MSRN group> <option>,
                        [DSAV = <daylight saving>,
                        TZDIR = <time zone direction> | P def],
                        TZ = <time zone> <option>,
                        FLNAME = <full network name> <option>,
                        CIFN = <add country initials to FLNAME> <option>,
                        SHNAME = <short network name> <option>,
                        CISN = <add country initials to SHNAME> <option>,
                        VMSC = <virtual MSC address index> <option>,
                        VVLR = <virtual VLR address index> <option>,
                        HYPO = <hypo-LAC paging> <option>,
                        ISP = <intelligent selective paging> <option>,
                        DRP = <dedicated RNC paging> <option>,
                        PPREV = <paging preventation> <option>,
                        HONLA = <handover number range index for LA> <option>,
                        EQPLMN = <equivalent PLMN index for LA> <option>),
                        EMLPP = <eMLPP preventation for HO> <option>)...;
                    """
                    if str(dataframe[NAME][index]) != "nan":
                        mml_command = "ZELE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LAC",valor=dataframe[LAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RNGP",valor=dataframe[RNGP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DSAV",valor=dataframe[DSAV][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TZDIR",valor=dataframe[TZDIR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TZ",valor=dataframe[TZ][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FLNAME",valor=dataframe[FLNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CIFN",valor=dataframe[CIFN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SHNAME",valor=dataframe[SHNAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CISN",valor=dataframe[CISN][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VMSC",valor=dataframe[VMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VVLR",valor=dataframe[VVLR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HYPO",valor=dataframe[HYPO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DRP",valor=dataframe[DRP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PPREV",valor=dataframe[PPREV][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HONLA",valor=dataframe[HONLA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EQPLMN",valor=dataframe[EQPLMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EMLPP",valor=dataframe[EMLPP][index],separador=";", comillas="")

                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'network_location_areas':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # EI - Network Location Area Address Handling
            # EIO OUTPUT NETWORK LOCATION AREA DATA   :   ZEIO:14000:;
            # EIA ADD LOCATION AREA TO NETWORK   :
            # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985792","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'LOCATION_AREA_CODE', 'REFERENCE_LOCATION_AREA_CODE', 'MSC_-_MSC_ISDN_NUMBER_-MISDN-',
                      'MSC_-_NATURE_OF_ADDRESS_-MNA-', 'MSC_-_MSPC', 'MSC_-_MSNC', 'VLR_-_VLR_ISDN_NUMBER_-VISDN-', 'VLR_-_NATURE_OF_ADDRESS_-VNA-',
                      'VLR_-_VSPC', 'VLR_-_VSNC', 'VLR_INQUIRY_ALLOWED_-VLRS-', 'CALL_TRACING_ALLOWED_-TRA-', 'INTER_MSC_HANDOVER_ALLOWED_-IMSC-',
                      'CELL_IDENTIFICATION_METHOD_-CID-', 'BSSAP_VERSION_-VER-', 'NEIGHBOUR_POOL_AREA_INDEX_-NPAI-', 'ILS', 'MOBILE_COUNTRY_CODE_-MCC-',
                      'MOBILE_NETWORK_CODE_-MNC-', 'NEW_MOBILE_COUNTRY_CODE_-NMCC-', 'NEW_MOBILE_NETWORK_CODE_-NMNC-', 'INCLUDE_IN_POOL_CONCEPT_-INC-']

            LAC = llaves[2]
            REFERENCE_LOCATION_AREA_CODE= llaves[3]
            MISDN = llaves[4]
            MNA = llaves[5]
            MSPC = llaves[6]
            MSNC = llaves[7]
            VISDN = llaves[8]
            VNA = llaves[9]
            VSPC = llaves[10]
            VSNC = llaves[11]
            VLRS = llaves[12]
            TRA = llaves[13]
            IMSC = llaves[14]
            CID = llaves[15]
            VER = llaves[16]
            NPAI = llaves[17]
            ILS= llaves[18]
            MCC = llaves[19]
            MNC = llaves[20]
            NMCC = llaves[21]
            NMNC = llaves[22]
            INC = llaves[23]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # EIO OUTPUT NETWORK LOCATION AREA DATA   :
                    # ZEIO:14000:;
                    """
                    EIO: [<location area code>... | <all> def] :
                    [MCC = <mobile country code>,
                    MNC = <mobile network code>] <option>,
                    [INCSEL = <include in pool concept selector> <option> | A def];
                    """
                    if str(dataframe[LAC][index]) != "nan" :
                        mml_command_activate = "ZEIO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[LAC][index],separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MNC",valor=dataframe[MNC][index],separador=",;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # EIA ADD LOCATION AREA TO NETWORK
                    # ZEIA:14000,:MISDN=573104438064,MNA=IN,:VISDN=573104438064,VNA=IN,:VLRS=Y,TRA=Y,IMSC=Y,CID=CGI,VER=49:MCC=732,MNC=101,:;
                    """
                        EIA: <location area code>,
                        [<reference location area code>]:
                        [ MISDN = <MSS ISDN number>,
                        [MNA = <MSS NA> | NA def],
                         MSPC= <MSS SPC> <option>,
                        [MSNC = <MSS SNC> | NA0 def <option>] ] :
                        [ VISDN = <VLR ISDN number>,
                        [VNA = <VLR NA> | NA def],
                        VSPC = <VLR SPC> <option>,
                        [VSNC = <VLR SNC> | NA0 def <option>] ] :
                        [[VLRS = <VLR inquiry allowed> | Y def],
                        [TRA = <call tracing allowed> | Y def],
                        [IMSC = <inter-MSS ho allowed> | Y def],
                        [CID = <cell identification method> | CGI def],
                        [VER = <BSSAP version> | 15 def],
                        [NPAI = <neighbor pool area index> | NONE def] ] :
                        [[MCC = <mobile country code>,
                        MNC = <mobile network code>] | own MCC and MNC def <option>],
                        [ILS = <identical lac switch> | N def ] ;
                    """
                    if str( dataframe[LAC][index] ) != "nan" :
                        mml_command = "ZEIA:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[LAC][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[REFERENCE_LOCATION_AREA_CODE][index],separador=",:", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MISDN",valor=dataframe[MISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNA",valor=dataframe[MNA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MSPC",valor=dataframe[MSPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MSNC",valor=dataframe[MSNC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VISDN",valor=dataframe[VISDN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VNA",valor=dataframe[VNA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VSPC",valor=dataframe[VSPC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VSNC",valor=dataframe[VSNC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VLRS",valor=dataframe[VLRS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRA",valor=dataframe[TRA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSC",valor=dataframe[IMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CID",valor=dataframe[CID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NPAI",valor=dataframe[NPAI][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCC",valor=dataframe[MCC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MNC",valor=dataframe[MNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ILS",valor=dataframe[ILS][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'ranap_timers':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # E2 - Radio Network Controller Parameter Handling in MSS
            # E2J INTERROGATE RNC VERSION SPECIFIC INFORMATION   :   ZE2J:VER=R99:;
            # E2N MODIFY RNC VERSION SPECIFIC INFORMATION        :   ZE2N:VER=R99,TYPE=TIM:0,1000;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN01163025","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'RNC_PARAMETER_SET_-VER-',  'INFORMATION_TYPE_-TYPE-', 'INDEX_OF_PARAMETER_SET',
                      'VALUE_OF_THE_RNC_PARAMETER_SET' ]

            VER = llaves[2]
            TYPE = llaves[3]
            INDEX = llaves[4]
            VALUE = llaves[5]



            if accion == "CREATE":
                mml = []
                mml_activate = []
                version = ""
                cont=0

                for index, row in dataframe.iterrows():

                    # E2J INTERROGATE RNC VERSION SPECIFIC INFORMATION   :
                    # ZE2J:VER=R99:;
                    """
                        E2J: [ VER = <RNC parameter set> | all def ];
                    """
                    if str(dataframe[VER][index]) != "nan" and str(dataframe[VER][index]) != version :
                        version = str(dataframe[VER][index])
                        mml_command_activate = "ZE2J:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="VER",valor=dataframe[VER][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # E2N MODIFY RNC VERSION SPECIFIC INFORMATION        :
                    # ZE2N:VER=R99,TYPE=TIM:0,1000;
                    """
                        E2N: VER = <RNC parameter set>,
                        TYPE = <information type>:
                        <index>,
                        [ <value> | def ] ;
                    """
                    if str( dataframe[VER][index] ) != "nan"  :
                        mml_command = "ZE2N:"
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INDEX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[VALUE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'rnc_amr_mode_sets':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #      E9 - General RNW Parameter Handling in MSS
            # E9O OUTPUT MODE SETS OF AMR CODECS    :   ZE9O:TYPE=NB,ID=0;
            # E9P DEFINE MODE SETS FOR AMR CODECS   :   ZE9P:TYPE=NB,:SCSADD=5:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN70606895","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'MODE_SET_TYPE_-TYPE-', 'MODE_SET_ID_-ID-',
                      'OPTIMISATION_MODE_ALLOWED_-OM-', 'ADD_MODES_TO_SCS_-SCSADD-',
                      'REMOVE_MODES_FROM_SCS_-SCSREM-', 'ADD_MODES_TO_ACS_-ACSADD-',  'REMOVE_MODES_FROM_ACS_-ACSREM-']

            TYPE = llaves[2]
            ID = llaves[3]
            OM = llaves[4]
            SCSADD = llaves[5]
            SCSREM = llaves[6]
            ACSADD = llaves[7]
            ACSREM = llaves[8]

            if accion == "CREATE":
                mml = []
                mml_activate = ['ZE9O:TYPE=NB;']

                version = ""
                cont=0
                for index, row in dataframe.iterrows():

                    # E9O OUTPUT MODE SETS OF AMR CODECS    :
                    # ZE9O:TYPE=NB,ID=0;
                    """
                        E9O: [TYPE = <mode set type>,
                        ID = <mode set id>];
                    """
                    if str(dataframe[TYPE][index]) != "nan"  :
                        mml_command_activate = "ZE9O:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ID",valor=dataframe[ID][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # E9P DEFINE MODE SETS FOR AMR CODECS   :
                    # ZE9P:TYPE=NB,:SCSADD=5:;
                    """
                        E9P: TYPE = <mode set type>,
                        [ID = <mode set id>]:
                        [[OM = <optimisation mode allowed> |N def],
                        [SCSADD = <add modes to SCS>...| SCSREM
                        = <remove modes from SCS>...]: [ACSADD =
                        <add modes to ACS>...| ACSREM = <remove
                        modes from ACS>...]];
                    """
                    if str( dataframe[TYPE][index] ) != "nan"  :
                        mml_command = "ZE9P:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ID",valor=dataframe[ID][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OM",valor=dataframe[OM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCSADD",valor=dataframe[SCSADD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SCSREM",valor=dataframe[SCSREM][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACSADD",valor=dataframe[ACSADD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACSREM",valor=dataframe[ACSREM][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'rnc_version_information':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                  E2 - Radio Network Controller Parameter Handling in MSS
            # E2J INTERROGATE RNC VERSION SPECIFIC INFORMATION   :   ZE2J:VER=R5;
            # E2N MODIFY RNC VERSION SPECIFIC INFORMATION        :   ZE2N:VER=R99,TYPE=TIM:7,3000;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN01163025","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'RNC_PARAMETER_SET_-VER-', 'INFORMATION_TYPE_-TYPE-', 'INDEX', 'VALUE']

            VER = llaves[2]
            TYPE = llaves[3]
            INDEX= llaves[4]
            VALUE= llaves[5]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                clase =""

                cont=0
                for index, row in dataframe.iterrows():

                    # E2J INTERROGATE RNC VERSION SPECIFIC INFORMATION   :
                    # ZE2J:VER=R5;
                    """
                        E2J: [ VER = <RNC parameter set> | all def ];
                    """
                    if str(dataframe[VER][index]) != "nan"  and  str(dataframe[VER][index]) != clase :
                        clase = str(dataframe[VER][index])
                        mml_command_activate = "ZE2J::"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="VER",valor=dataframe[VER][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # E2N MODIFY RNC VERSION SPECIFIC INFORMATION        :
                    # ZE2N:VER=R99,TYPE=TIM:7,3000;
                    """
                        E2N: VER = <RNC parameter set>,
                        TYPE = <information type>:
                        <index>,
                        [ <value> | def ] ;
                    """
                    if str( dataframe[VER][index] ) != "nan"  :
                        mml_command = "ZE2N:"
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INDEX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[VALUE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
