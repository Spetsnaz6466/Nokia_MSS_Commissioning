"""
Esta clase maneja las hojas relacionadas a la tarificacion.
"""

from core import *

class Charging(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, chu, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['cdr_generation', 'cdr_saving_parameters', 'change_groups', 'charging_cases',
                 'charging_day_classes', 'charging_parameters', 'charging_zones', 'hot_billing',
                 'origin_analysis']

        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))

        # Cargando datafill con la caracteristica en accion
        if hoja == 'cdr_generation':
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion=['ORIG', 'ROAM', 'TERM', 'EVE', 'LOCA', 'SMS', 'SUPS'], key= 2, df_version= df_version )
        else:
            dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion,df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "cdr_generation":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                        GT - Detailed Charging Handling
            # GTI INTERROGATE CHARGING PARAMETERS   :   ZGTI:CDR:ORIG:CHU=0:;
            #                                           ZGTI:CDR:SUPS,CFU:CHU=0:;
            # GTM MODIFY CDR GENERATION PARAMETERS  :   ZGTM:ORIG:1,CHA:;
            #                                           ZGTM:SUPS,CFU:1,ALL:;
            ##################################################################################################

            print(colored("Documento ZRII MML Commands a usar: DN985905","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'CALL_TYPE_OR_EVENT_GROUP',
                      'SUPPLEMENTARY_SERVICE', 'CALL_TYPE_OR_EVENT',
                      'CDR_GENERATION_PARAMETER_-_CALL_TYPES_1',
                      'CDR_GENERATION_PARAMETER_-_CALL_TYPES_2',
                      'CDR_GENERATION_PARAMETER_-_EVE_-_LOCA',
                      'CDR_GENERATION_PARAMETER_-_CAMEL_IN_CDR',
                      'CDR_GENERATION_PARAMETER_-_CAMEL_SERVICE_DATA',
                      'CUSTOM_PARA1_NAME', 'CUSTOM_PARA1_VALUE', 'CUSTOM_PARA2_NAME', 'CUSTOM_PARA2_VALUE',
                      'CUSTOM_PARA3_NAME', 'CUSTOM_PARA4_VALUE', 'REMARKS']

            CALL_TYPE_OR_EVENT_GROUP= llaves[2]
            SUPPLEMENTARY_SERVICE= llaves[3]
            CALL_TYPE_OR_EVENT= llaves[4]
            CALL_TYPES_1  = llaves[5]
            CALL_TYPES_2  = llaves[6]
            LOCA = llaves[7]
            CAMEL_IN_CDR = llaves[8]
            CAMEL_SERVICE_DATA = llaves[9]
            REMARKS= llaves[16]

            if accion == "CREATE":
                mml = []
                mml_activate = []
                CALL_TYPE = ""
                SERVICE = ""
                cont=0

                for index, row in dataframe.iterrows():

                    # GTI INTERROGATE CHARGING PARAMETERS   :
                    # ZGTI:CDR:ORIG:CHU=0:;
                    """
                        GTI: [ <charging parameters> | <PAR> def ]:
                        [ <call type or event group> ],
                        [ <supplementary service>],
                        [ <supplementary service code> ]:
                        [ CHU=<chu pair index> | <0> def ];
                    """
                    if str(dataframe[CALL_TYPE_OR_EVENT_GROUP][index]) != CALL_TYPE and str(dataframe[SUPPLEMENTARY_SERVICE][index]) == "nan":
                        CALL_TYPE = str(dataframe[CALL_TYPE_OR_EVENT_GROUP][index])

                        for chu0 in range(int(chu)):
                            # Aplica para CHU desde 0 al valor de CHU
                            mml_command_activate = "ZGTI:CDR:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[CALL_TYPE_OR_EVENT_GROUP][index],separador=":", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SUPPLEMENTARY_SERVICE][index],separador=",:", comillas="")
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CHU",valor=chu0 , separador=";", comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1

                    # GTI INTERROGATE CHARGING PARAMETERS   :
                    # ZGTI:CDR:SUPS,CFU:CHU=0:;
                    # ESTE MML ESTA CUSTOMUZADO
                    if str(dataframe[SUPPLEMENTARY_SERVICE][index]) != 'nan'  and str(dataframe[SUPPLEMENTARY_SERVICE][index]) != SERVICE:
                        SERVICE   = str(dataframe[SUPPLEMENTARY_SERVICE][index])
                        mml_command_activate = "ZGTI:CDR:SUPS,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SUPPLEMENTARY_SERVICE][index],separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[REMARKS][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZGTM:ORIG:1,CHA:;
                    """
                       GTM:<call type or event group>,[<supplementary service>],[<supplementary
                        service code>]:<call type or event>,<cdr generation parameter value>;
                    """
                    if str(dataframe[SUPPLEMENTARY_SERVICE][index]) == "nan" and str(dataframe[CALL_TYPES_1][index]) != "NOT IN USE":
                        if str(dataframe[CALL_TYPES_2][index]) == 'nan' and str(dataframe[LOCA][index]) == 'nan':
                            cont+=1
                            mml_command = "ZGTM:"
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CALL_TYPE_OR_EVENT_GROUP][index],separador=":", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPE_OR_EVENT][index] , separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPES_1][index] , separador=":;", comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # ZGTM:EVE:1,OFF:;
                    """
                       GTM:<call type or event group>,[<supplementary service>],[<supplementary
                        service code>]:<call type or event>,<cdr generation parameter value>;
                    """
                    if str(dataframe[SUPPLEMENTARY_SERVICE][index]) == "nan" and str(dataframe[CALL_TYPES_1][index]) == 'nan':
                        if str(dataframe[CALL_TYPES_2][index]) == 'nan' and str(dataframe[LOCA][index]) not in ['nan','NOT IN USE']:
                            cont+=1
                            mml_command = "ZGTM:"
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CALL_TYPE_OR_EVENT_GROUP][index],separador=":", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPE_OR_EVENT][index] , separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[LOCA][index] , separador=":;", comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # ZGTM:SMS:1,ALL:;
                    """
                       GTM:<call type or event group>,[<supplementary service>],[<supplementary
                        service code>]:<call type or event>,<cdr generation parameter value>;
                    """
                    if str(dataframe[SUPPLEMENTARY_SERVICE][index]) == "nan" and str(dataframe[CALL_TYPES_1][index]) == 'nan':
                        if str(dataframe[CALL_TYPES_2][index]) not in ['nan', 'NOT IN USE'] and str(dataframe[LOCA][index]) == 'nan':
                            cont+=1
                            mml_command = "ZGTM:"
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CALL_TYPE_OR_EVENT_GROUP][index],separador=":", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPE_OR_EVENT][index] , separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPES_2][index] , separador=":;", comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # ZGTM:SUPS,CFU:1,ALL:;
                    """
                       GTM:<call type or event group>,[<supplementary service>],[<supplementary
                        service code>]:<call type or event>,<cdr generation parameter value>;
                    """
                    if str(dataframe[SUPPLEMENTARY_SERVICE][index]) != "nan" and str(dataframe[CALL_TYPES_1][index]) == 'nan':
                        if str(dataframe[CALL_TYPES_2][index]) not in ['N/A', 'NOT IN USE'] and str(dataframe[LOCA][index]) == 'nan':
                            cont+=1
                            mml_command = "ZGTM:"
                            mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CALL_TYPE_OR_EVENT_GROUP][index],separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SUPPLEMENTARY_SERVICE][index] , separador=":", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPE_OR_EVENT][index] , separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CALL_TYPES_2][index] , separador=":;", comillas="")
                            mml.append(mml_command)
                            cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "cdr_saving_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #       GE - CDR and Report Saving Handling
            # GEI INTERROGATE STORING PARAMETERS   :   ZGEI:0:CHU=0:PAR=STO:;
            # GET SET DATA BLOCK STORING TIME:         ZGET:0:TIME=23-59	FFC=YES	;
            # GEV SET DATA BLOCK STORING TIME INTERVAL:  ZGEV:0:INT=5	FFC=NO	;
            # GEF SET INTERVAL FOR NEW ATTEMPT OF DATA STORING:  ZGEF:0:INT=5;
            # GES SET ALARM LIMITS:
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN09172574","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SERVICE', 'TIME_-TIME-',
                            'FORCED_FILE_CHANGE_FOR_TIME_ZGET_-FFC-', 'TIME_INTERVAL_ZGEV_-INT-',
                            'FORCED_FILE_CHANGE_FOR_INT_ZGEV_-FFC-', 'TIME_INTERVAL_ZGEF_-INT-',
                            'ALARM_SET_LIMIT_-SL-', 'ALARM_RESET_LIMIT_-RL-',
                            'SET_OF_PARAMETERS_ZGEI', 'CHU_PAIR_INDEX_ZGEI']

            SERVICE= llaves[2]
            TIME = llaves[3]
            FORCED_FILE_CHANGE_FOR_TIME_ZGET = llaves[4]
            TIME_INTERVAL_ZGEV = llaves[5]
            FORCED_FILE_CHANGE_FOR_INT_ZGEV = llaves[6]
            TIME_INTERVAL_ZGEF = llaves[7]
            SL = llaves[8]
            RL = llaves[9]
            SET_OF_PARAMETERS_ZGEI= llaves[10]
            CHU_PAIR_INDEX_ZGEI= llaves[11]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # GEI INTERROGATE STORING PARAMETERS
                    # ZGEI:0:CHU=0:PAR=STO:;
                    """
                        GEI: [ <service> | 0 def ]:
                        [ CHU = <chu pair index> | 0 def ]:
                        [ PAR = <set of parameters> | <all parameters> def ];
                    """
                    mml_command_activate = "ZGEI:"
                    mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[SERVICE][index],separador=":", comillas="")
                    mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CHU",valor=dataframe[CHU_PAIR_INDEX_ZGEI][index],separador=":PAR=STO:;", comillas="")
                    mml_activate.append(mml_command_activate)
                    cont+=1

                    # GET SET DATA BLOCK STORING TIME:
                    # ZGET:0:TIME=23-59,FFC=YES	;
                    """
                        GET: [ <service> | 0 def ]:
                        [ TIME = <time> | no time defined def ],
                        [ FFC = <forced file change> | <current> def ];
                    """
                    if str(dataframe[SERVICE][index]) != "nan":
                        mml_command = "ZGET:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SERVICE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIME",valor=dataframe[TIME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FFC",valor=dataframe[FORCED_FILE_CHANGE_FOR_TIME_ZGET][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # GEF SET INTERVAL FOR NEW ATTEMPT OF DATA STORING:
                    # ZGEF:0:INT=5;
                    """
                        GEF: [<service> | 0 def ]:
                        [INT = <time interval> | no time interval changed def ];
                    """
                    if str(dataframe[SERVICE][index]) != "nan":
                        mml_command = "ZGEF:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SERVICE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT",valor=dataframe[TIME_INTERVAL_ZGEF][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # GEV SET DATA BLOCK STORING TIME INTERVAL:
                    # ZGEV:0:INT=5,FFC=;
                    """
                        GEV: [ <service> | 0 def ]:
                        [ INT = <time interval> | no time interval defined def ],
                        [ FFC = <forced file change> | <current> def ];
                    """
                    if str(dataframe[SERVICE][index]) != "nan":
                        mml_command = "ZGEV:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SERVICE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT",valor=dataframe[TIME_INTERVAL_ZGEV][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FFC",valor=dataframe[FORCED_FILE_CHANGE_FOR_INT_ZGEV][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # GES SET ALARM LIMITS:
                    # ZGES:0:SL=5,RL=;
                    """
                        GES: [<service> | 0 def]:
                        SL = <alarm set limit>,
                        RL = <alarm reset limit>;
                    """
                    if str(dataframe[SERVICE][index]) != "nan":
                        mml_command = "ZGES:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SERVICE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SL",valor=dataframe[SL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RL",valor=dataframe[RL][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'change_groups':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                         GG - Change Groups Handling
            # GGC CREATE CHANGE GROUP:   GGC:1,2,,1:;
            # GGM MODIFY CHANGE GROUP:     ZGGM:2,21,ADD,17-15,2;   (ADD / DEL / MOD)
            # GGI INTERROGATE CHANGE GROUP:    ZGGI:2,21;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985862","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CHANGE_GROUP', 'DAY_CLASS', 'CHANGE_TIME',
                      'CHARGE_RATE_INDEX', 'MODE']

            CHANGE_GROUP= llaves[2]
            DAY_CLASS= llaves[3]
            CHANGE_TIME= llaves[4]
            CHARGE_RATE_INDEX= llaves[5]
            MODE= llaves[6]


            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # GGI INTERROGATE CHANGE GROUP:
                    # ZGGI:2,21;
                    """
                        GGI:<day class>, [<change group> | <all> def ];
                    """
                    mml_command_activate = "ZGGI:"
                    mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[DAY_CLASS][index],separador=",", comillas="")
                    mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[CHANGE_GROUP][index],separador=";", comillas="")
                    mml_activate.append(mml_command_activate)
                    cont+=1

                    # GGC CREATE CHANGE GROUP:
                    # ZGGC:1,2,,1:;
                    """
                        GGC: <day class>, <change group>,
                        [<change time> | <no change time> def ]...(max 7),
                        <charge rate index>...(max 8);
                    """
                    if str(dataframe[CHANGE_GROUP][index]) != "nan":
                        mml_command = "ZGGC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHANGE_GROUP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHANGE_TIME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHARGE_RATE_INDEX][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'charging_day_classes':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # GD - Day Classes Handling
            # GDI INTERROGATE DAY CLASSES :   ZGDI;
            # GDC CREATE SPECIAL DAY      :   ZGDC:2022-12-25,:;
            # GDM MODIFY DAY CLASS        :   ZGDM:SUN,2,,,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN9817383","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'WEEK_DAY', 'SPECIAL_DAYS',
                      'DAY_CLASS_IN_GROUP1', 'DAY_CLASS_IN_GROUP2', 'DAY_CLASS_IN_GROUP3',
                      'DAY_CLASS_IN_GROUP4']

            WEEK_DAY= llaves[2]
            SPECIAL_DAYS= llaves[3]
            DAY_CLASS_IN_GROUP1= llaves[4]
            DAY_CLASS_IN_GROUP2= llaves[5]
            DAY_CLASS_IN_GROUP3= llaves[6]
            DAY_CLASS_IN_GROUP4= llaves[7]

            if accion == "CREATE":
                mml = []
                mml_activate = ['ZGDI;']

                cont=0
                for index, row in dataframe.iterrows():
                    cont+=1

                    # GDM MODIFY DAY CLASS
                    # ZGDM:SUN,2,,,:;
                    """
                        GDM:<weekday>...,[day class in group 1 ],
                        [day class in group 2 ],
                        [day class in group 3 ],
                        [day class in group 4 ];
                    """
                    if str(dataframe[WEEK_DAY][index]) != "nan" :
                        mml_command = "ZGDM:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[WEEK_DAY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP4][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # GDC CREATE SPECIAL DAY
                    # ZGDC:2022-12-25,:;
                    """
                        GDC:<special day>...,[day class in group 1 ],
                        [day class in group 2 ],
                        [day class in group 3 ],
                        [day class in group 4 ];
                    """
                    if str( dataframe[SPECIAL_DAYS][index] ) != "nan" :
                        mml_command = "ZGDC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SPECIAL_DAYS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_IN_GROUP4][index],separador="::", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'charging_parameters':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # IF - Virtual Data Storing Device Handling
            # IFI INTERROGATE DISK FILE INFORMATION            :   ZIFI:CHU,0:GSMCHA;
            # IFF DEFINE FILE AND STORING RELATED PARAMETERS   :   ZIFF:CHU,0:GSMCHA:SIZE=5000,AMO=2000,COMP=OFF,OPT=OFF,SKIP=DIS,:;
            # IFT DEFINE TIME CONTROL FOR CHANGING DISK FILES  :   ZIFT:CHU,0:GSMCHA:INT=00-10,TIME=00-00:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN00152816","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT', 'UNIT_PAIR_INDEX', 'APPLICATION_NAME',
                      'TIME_INTERVAL_-INT-', 'TIME_FOR_CHANGING_DISK_FILES_ONCE_A_DAY_-TIME-',
                      'DISK_FILE_SIZE_-SIZE-', 'DISK_FILE_AMOUNT_-AMO-',
                      'COMPRESSION_MODE_-COMP-', 'OPTIMIZATION_MODE_-OPT-',
                      'SKIPPING_MODE_-SKIP-', 'OVERWRITE_MODE_-OVERW-',
                      'STORING_TARGET_-TARGET-']

            UNIT= llaves[2]
            INDEX= llaves[3]
            APPLICATION_NAME= llaves[4]
            INT = llaves[5]
            TIME = llaves[6]
            SIZE = llaves[7]
            AMO = llaves[8]
            COMP = llaves[9]
            OPT = llaves[10]
            SKIP = llaves[11]
            OVERW = llaves[12]
            TARGET = llaves[13]


            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # IFI INTERROGATE DISK FILE INFORMATION
                    # ZIFI:CHU,0:GSMCHA:B;
                    """
                        IFI: ( <unit> | <unit>, <unit pair index> ):
                        <application>:
                        [ <page> ];
                    """
                    if str(dataframe[UNIT][index]) != "nan" :
                        mml_command_activate = "ZIFI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[UNIT][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[INDEX][index],separador=":", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[APPLICATION_NAME][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZIFF:CHU,0:GSMCHA:SIZE=5000,AMO=2000,COMP=OFF,OPT=OFF,SKIP=DIS,OVERW=DIS,TARGET=WDU;
                    """
                        IFF: ( <unit> | <unit>, <unit pair index> ):
                        <application>:
                        ( SIZE = <disk file size> |
                        AMO = <disk file amount> |
                        COMP = <compression mode> |
                        OPT = <optimization mode> |
                        SKIP = <skipping mode> |
                        OVERW = <overwrite mode> |
                        TARGET = <storing target I/O device> )...;
                    """
                    if str( dataframe[UNIT][index] ) != "nan" :
                        mml_command = "ZIFF:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[APPLICATION_NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SIZE",valor=dataframe[SIZE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AMO",valor=dataframe[AMO][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="COMP",valor=dataframe[COMP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OPT",valor=dataframe[OPT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SKIP",valor=dataframe[SKIP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OVERW",valor=dataframe[OVERW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TARGET",valor=dataframe[TARGET][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZIFT:CHU,0:GSMCHA:INT=00-10,TIME=00-00:;
                    """
                        IFT: ( <unit> | <unit>, <unit pair index> ):
                        <application>:
                        ( INT = <time interval> |
                        TIME = <time> )...;
                    """
                    if str( dataframe[UNIT][index] ) != "nan" :
                        mml_command = "ZIFT:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[APPLICATION_NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INT",valor=dataframe[INT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIME",valor=dataframe[TIME][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'charging_zones':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # GN - Charging Zones Handling
            # GNI INTERROGATE CHARGING ZONE : ZGNI:1;
            # GNC CREATE CHARGING ZONE      : ZGNC:1,SYNC,1,1:0.0-0.0,0.0-0.0,0.0-0.0,0.0-0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0:TNI,N;
            # GNM MODIFY CHARGING ZONE      :
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99181959","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CHARGING_ZONE_NUMBER', 'CHARGING_METHOD',
                      'CHANGE_GROUP', 'DAY_CLASS_GROUP', 'RI',
                      'RATE_AND_REPEATED_PULSE_TRAIN_-R1-',
                      'RATE_AND_REPEATED_PULSE_TRAIN_-R2-',
                      'RATE_AND_REPEATED_PULSE_TRAIN_-R3-',
                      'RATE_AND_REPEATED_PULSE_TRAIN_-R4-', 'PULSE_TRAIN_-PLT1-',
                      'PULSE_TRAIN_-PLT2-', 'PULSE_TRAIN_-PLT3-', 'PULSE_TRAIN_-PLT4-',
                      'FREE_TIME_-FT1-', 'FREE_TIME_-FT2-', 'FREE_TIME_-FT3-',
                      'FREE_TIME_-FT4-', 'TIME_TARIFF', 'ONE_TIME_CHARGE',
                      'DURATION_TIME_OF_PERIOD', 'FREE_TIME_SECONDS', 'TARIFF_TYPE_-TTY-',
                      'CHARGING_ONLY_AOC_-OAOC-']


            CHARGING_ZONE_NUMBER= llaves[2]
            CHARGING_METHOD= llaves[3]
            CHANGE_GROUP= llaves[4]
            DAY_CLASS_GROUP= llaves[5]
            RI= llaves[6]
            R1 = llaves[7]
            R2 = llaves[8]
            R3 = llaves[9]
            R4 = llaves[10]
            PLT1 = llaves[11]
            PLT2 = llaves[12]
            PLT3 = llaves[13]
            PLT4 = llaves[14]
            FT1 = llaves[15]
            FT2 = llaves[16]
            FT3 = llaves[17]
            FT4 = llaves[18]
            TIME_TARIFF= llaves[19]
            ONE_TIME_CHARGE= llaves[20]
            DURATION_TIME_OF_PERIOD= llaves[21]
            FREE_TIME_SECONDS= llaves[22]
            TTY = llaves[23]
            OAOC = llaves[24]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # GNI INTERROGATE CHARGING ZONE
                    # ZGNI:1;
                    """
                        GNI: [ <charging zone number>... | <all> def ];
                    """
                    if str( dataframe[CHARGING_ZONE_NUMBER][index] ) != "nan" :
                        mml_command_activate = "ZGNI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[CHARGING_ZONE_NUMBER][index],separador=",", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # GNC CREATE CHARGING ZONE
                    # ZGNC:1,SYNC,1,1:0.0-0.0,0.0-0.0,0.0-0.0,0.0-0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0:TNI,N;
                    """
                        GNC: <charging zone number>, <charging method>,
                        [ <change group> | <no change group> def ],
                        [ <day class group> | <day class group 1> def ] <option>:
                        [ R1 = <rate 1 - repeated pulse train 1> |
                        <no rate 1 and repeated pulse train 1> def ],
                        [ R2 = <rate 2 - repeated pulse train 2> |
                        <no rate 2 and repeated pulse train 2> def ],
                        [ R3 = <rate 3 - repeated pulse train 3> |
                        <no rate 3 and repeated pulse train 3> def ],
                        [ R4 = <rate 4 - repeated pulse train 4> |
                        <no rate 4 and repeated pulse train 4> def ],
                        [ PLT1 = <pulse train 1> | <no pulse train 1> def ],
                        [ PLT2 = <pulse train 2> | <no pulse train 2> def ],
                        [ PLT3 = <pulse train 3> | <no pulse train 3> def ],
                        [ PLT4 = <pulse train 4> | <no pulse train 4> def ],
                        [ FT1 = <free time 1> | <no free time 1> def ],
                        [ FT2 = <free time 2> | <no free time 2> def ],
                        [ FT3 = <free time 3> | <no free time 3> def ],
                        [ FT4 = <free time 4> | <no free time 4> def ]:
                        [ TTY = <tariff type> | <tariff type not indicated > def ],
                        [ OAOC = <charging only for AOC> | <no> def ];
                    """
                    if str( dataframe[CHARGING_ZONE_NUMBER][index] ) != "nan" :
                        mml_command = "ZGNC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHARGING_ZONE_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHARGING_METHOD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHANGE_GROUP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[DAY_CLASS_GROUP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[R1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[R2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[R3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[R4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PLT1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PLT2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PLT3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PLT4][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[FT1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[FT2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[FT3][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[FT4][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[TTY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[OAOC][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'origin_analysis':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #           RV - Origin Analysis Handling
            # RVI INTERROGATE ANALYSIS   :
            # RVC CREATE ANALYSIS   :
            # GDM MODIFY DAY CLASS        :   ZGDM:SUN,2,,,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN985792","green"))



            llaves = ['Unnamed: 0', 'ACTION $', 'SUBSCRIBER_CATEGORY', 'CELL_TARIFF',
                      'MOBILE_STATION_CLASSMARK', 'CHARGING_ORIGIN']


            SUBSCRIBER_CATEGORY= llaves[2]
            CELL_TARIFF= llaves[3]
            MOBILE_STATION_CLASSMARK= llaves[4]
            CHARGING_ORIGIN= llaves[5]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RVI INTERROGATE ANALYSIS
                    # ZRVI:CPC=ORD,:;
                    """
                        RVI:[ (CPC = <subscriber category>|<all> def),
                        (TARIFF = <cell tariff>|<all> def),
                        (CLASSM = <mobile station classmark>|<all> def) ]...;
                    """
                    if str(dataframe[SUBSCRIBER_CATEGORY][index]) != "nan" :
                        mml_command_activate = "ZRVI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CPC",valor=dataframe[SUBSCRIBER_CATEGORY][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="TARIFF",valor=dataframe[CELL_TARIFF][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CLASSM",valor=dataframe[MOBILE_STATION_CLASSMARK][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RVC CREATE ANALYSIS
                    # ZRVC:ORD,0,1:0:;
                    """
                        RVC:<subscriber category>,<cell tariff>,<mobile station classmark>:<charging origin>;
                    """
                    if str( dataframe[SUBSCRIBER_CATEGORY][index] ) != "nan" :
                        mml_command = "ZRVC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[SUBSCRIBER_CATEGORY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CELL_TARIFF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[MOBILE_STATION_CLASSMARK][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[CHARGING_ORIGIN][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'charging_cases':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #           RD - Digit Analysis Handling
            #           RI - Digit Analysis Interrogation
            # RIL INTERROGATE ANALYSIS COMPONENTS :   ZRIL:CHA=1;
            # RDE CREATE ANALYSIS COMPONENT       :   ZRDE:NCHA=NOCHARGE:CP=OE,TCI=N,:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar para ZRDE: DN986764","green"))
            print(colored("Documento MML Commands a usar para ZRIL: DN986764","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'CHARGING_CASE_NAME_-NCHA-',
                      'CHARGING_NUMBER_-CHA-', 'NEW_CHARGING_NAME_-NAME-',
                      'CHARGING_POINT_-CP-', 'MAIN_CHARGING_ZONE_-MCZ-',
                      'ADDITIONAL_CHARGING_ZONE_-ACZ-', 'INCOMING_ACCOUNTING_ZONE_-IAZ-IAC-',
                      'OUTGOING_ACCOUNTING_ZONE_-OAZ-OAC-',
                      'INTERRUPTION_OF_TIME_CHARGING_FOR_B_ON-HOOK_TIME_-TCI-',
                      'COUNTERS_SET_ON_OUTGOING_CIRCUIT_-OCCON-',
                      'COUNTERS_SET_ON_INCOMING_CIRCUIT_-ICCON-', 'PULSE_TRAIN_-PT-',
                      'DETAILED_CHARGING_-DC-', 'HANDLING_OF_CHARGING_-HC-',
                      'SUPPRESSION_OF_THE_FIRST_PULSE_OF_MAIN_CHARGING_-SPM-',
                      'SUPPRESSION_OF_THE_FIRST_PULSE_OF_ADDITIONAL_CHARGING_-SPA-',
                      'NO_CHARGE_INFORMATION_-NCB-', 'NAME_OF_CHARGING_MODIFICATION_-NCAM-',
                      'COUNTERS_RESET_ON_OUTGOING_CIRCUIT_-OCCOFF-',
                      'COUNTERS_RESET_ON_INCOMING_CIRCUIT_-ICCOFF-', 'TARIFF_TYPE_-TTY-',
                      'CHARGING_ONLY_FOR_AOC_-OACC-', 'CHARGING_START_METHOD_-CSM-',
                      'CHARGING_MODE_-CM-', 'CHECKING_OF_ASSOCIATED_ANALYSES_-CHECK-',
                      'ALTERNATIVE_-ALT-', 'SUBDESTINATION_NAME_-NSDEST-',
                      'DESTINATION_NAME_-NDEST-']

            NCHA = llaves[2]
            CHA = llaves[3]
            NAME = llaves[4]
            CP = llaves[5]
            MCZ = llaves[6]
            ACZ = llaves[7]
            IAC = llaves[8]
            OAC = llaves[9]
            TCI = llaves[10]
            OCCON = llaves[11]
            ICCON = llaves[12]
            PT = llaves[13]
            DC = llaves[14]
            HC = llaves[15]
            SPM = llaves[16]
            SPA = llaves[17]
            NCB = llaves[18]
            NCAM = llaves[19]
            OCCOFF = llaves[20]
            ICCOFF = llaves[21]
            TTY = llaves[22]
            OACC = llaves[23]
            CSM = llaves[24]
            CM = llaves[25]
            CHECK = llaves[26]
            ALT = llaves[27]
            NSDEST = llaves[28]
            NDEST = llaves[29]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RIL INTERROGATE ANALYSIS COMPONENTS
                    # ZRIL:CHA=1;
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
                    if str(dataframe[NCHA][index]) != "nan" :
                        mml_command_activate = "ZRIL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CHA",valor=dataframe[CHA][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RDE CREATE ANALYSIS COMPONENT
                    # ZRDE:NCHA=NOCHARGE:CP=OE,TCI=N,:;
                    """
                        RDE: ( NCHA = <name of charging> |
                        NSDEST = <name of subdestination> |
                        NDEST = <name of destination> |
                        ALT = [ <alternative> | <primary subdestination> def ] ) ... :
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
                    if str( dataframe[NCHA][index] ) != "nan" :
                        mml_command = "ZRDE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NSDEST",valor=dataframe[NSDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NDEST",valor=dataframe[NDEST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALT",valor=dataframe[ALT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CP",valor=dataframe[CP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PT",valor=dataframe[PT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TCI",valor=dataframe[TCI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OCCON",valor=dataframe[OCCON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ICCON",valor=dataframe[ICCON][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCZ",valor=dataframe[MCZ][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACZ",valor=dataframe[ACZ][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IAC",valor=dataframe[IAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OAC",valor=dataframe[OAC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TTY",valor=dataframe[TTY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CM",valor=dataframe[CM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCB",valor=dataframe[NCB][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NCAM",valor=dataframe[NCAM][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # RDN CREATE CONTINUATION ANALYSIS
                    # ZRDN::NCHA=CHARGE,CP=OE,HC=CI,SPM=N:SPA=N;
                    """
                        RDN : [ DIG = <digits> ... | ATYPE = [ <analysis type> | N def ] ] ... ,
                        TREE = <analysis tree> ,
                        [ CORG = [ <number of charging origin> | 0 def ] |
                        TMR = <transmission medium requirement> <option> | TON = [ <type of number> |
                        SUB def ] ] ... :
                        ( NCHA = <name of charging case> | CP = <charging point> | MCZ = <main charging
                        zone> |
                        ACZ = <additional charging zone> | IAC = <incoming accounting zone> |
                        OAC = <outgoing accounting zone> | PT = <pulse train> | DC = <detailed
                        charging> |
                        HC = <handling of charging> | SPM = <suppression of the first pulse of main
                        charging> |
                        SPA = <suppression of the first pulse of additional charging> |
                        TCI = <interruption of time charging for B on-hook time> | NCB = <no charge B
                        answered> ) ... ;
                                            """
                    if str( dataframe[NCHA][index] ) != "nan" :
                        mml_command = "ZRDN::"
                        mml_command = Core.formar_mml(mml_command, parametro="NCHA",valor=dataframe[NCHA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CP",valor=dataframe[CP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HC",valor=dataframe[HC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPM",valor=dataframe[SPM][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SPA",valor=dataframe[SPA][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == 'hot_billing':

            #-------------------------------# COMANDOS MML #-------------------------------#
            #           GB - Hot Billing Handling
            # GBI INTERROGATE PARAMETERS   :   ZRIL:CHA=1;
            ##################################################################################################

            print(colored("Documento MML Commands a usar para ZRDE: DN986764","green"))
            print(colored("Documento MML Commands a usar para ZRIL: DN986764","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'SENDING_STATE', 'RESENDING_MODE',
                      'RESENDING_DELAY', 'STORING_METHOD', 'SYNCHRONIZING_MODE',
                      'SYNCHRONIZING_STRING', 'ALARM_SET_LIMIT', 'ALARM_CANCEL_LIMIT',
                      'INDEX_OF_IP_ADDRESS', 'IP_ADDRESS', 'PORT', 'CDRS_PER_PACKET_-CDRS-',
                      'MAXIMUM_DELAY_-DEL-', 'ACKNOWLEDGEMENT_STATE_-ACK-',
                      'ACKNOWLEDGEMENT_STATUS_-ACK-', 'SENDING_WINDOW_-WIN-',
                      'ACKNOWLEDGEMENT_WAITING_TIME_-WAIT-', 'RESENDING_TIMES_-RES-',
                      'TRANSFER_PATH', 'PROTOCOL', 'CHARGING_HANDLING_COMPUTER_INDEX_-CHU-',
                      'APPLICATION_ENTITY_NAME_-AEN-', 'IP_ADDRESS_1_-ADDR1-',
                      'IP_ADDRESS_2_-ADDR2-', 'IP_ADDRESS_3_-ADDR3-', 'IP_ADDRESS_4_-ADDR4-',
                      'IP_ADDRESS_5_-ADDR5-', 'IP_ADDRESS_6_-ADDR6-', 'IP_ADDRESS_7_-ADDR7-',
                      'IP_ADDRESS_8_-ADDR8-', 'IP_ADDRESS_9_-ADDR9-',
                      'IP_ADDRESS_10_-ADDR10-', 'COTS_TRANSFER_PARAMETERS']


            SENDING_STATE= llaves[2]
            RESENDING_MODE= llaves[3]
            RESENDING_DELAY= llaves[4]
            STORING_METHOD= llaves[5]
            SYNCHRONIZING_MODE= llaves[6]
            SYNCHRONIZING_STRING= llaves[7]
            ALARM_SET_LIMIT= llaves[8]
            ALARM_CANCEL_LIMIT= llaves[9]
            INDEX_OF_IP_ADDRESS= llaves[10]
            IP_ADDRESS= llaves[11]
            PORT= llaves[12]
            CDRS = llaves[13]
            DEL = llaves[14]
            ACK = llaves[15]
            ACK = llaves[16]
            WIN = llaves[17]
            WAIT = llaves[18]
            RES = llaves[19]
            TRANSFER_PATH= llaves[20]
            PROTOCOL= llaves[21]
            CHU = llaves[22]
            AEN = llaves[23]
            ADDR1 = llaves[24]
            ADDR2 = llaves[25]
            ADDR3 = llaves[26]
            ADDR4 = llaves[27]
            ADDR5 = llaves[28]
            ADDR6 = llaves[29]
            ADDR7 = llaves[30]
            ADDR8 = llaves[31]
            ADDR9 = llaves[32]
            ADDR10 = llaves[33]
            COTS_TRANSFER_PARAMETERS= llaves[34]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RIL INTERROGATE ANALYSIS COMPONENTS
                    # GBI:[CHU = <chu pair index> | 0 def];
                    """
                        GBI:[CHU = <chu pair index> | 0 def];
                    """
                    if str(dataframe[CHU][index]) != "nan" :
                        mml_command_activate = "ZGBI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="CHU",valor=dataframe[CHU][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
