from core import *

class CCBS(Core):
    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """
        hojas =  ['ccbs_parameters_in_msc']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        #print(dataframe.keys())
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "ccbs_parameters_in_msc":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # MDS SET CCBS ANNOUNCEMENTS:          ZMDS: TYPE = , IND = , TIME = , CHA = , DTMF = ;
            # MDM MODIFY CCBS PARAMETER VALUES:    ZMDM:T1 = , T4 = , T10 = : SUP = ;
            # MDI INTERROGATE CCBS PARAMETER VALUES: ZMDI;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN01170321","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'RETENTION_TIMER_-T1-', 'RECALL_TIMER_-T4-',
                      'NOTIFICATION_TIMER_-T10-', 'MOBILE_ACCESS_METHOD_-SUP-',
                      'ANNOUNCEMENT_REQUEST_TYPE_-TYPE-', 'ANNOUNCEMENT_INDEX_-IND-',
                      'ANNOUNCEMENT_DURATION_-TIME-', 'ANNOUNCEMENT_CHARGE_-CHA-',
                      'DTMF_CONFIRMATION_REQUEST_-DTMF-' ]

            T1 = llaves[2]
            T4 = llaves[3]
            T10 = llaves[4]
            SUP = llaves[5]
            TYPE = llaves[6]
            IND = llaves[7]
            TIME = llaves[8]
            CHA = llaves[9]
            DTMF = llaves[10]

            if accion == accion:
                mml = []
                mml_activate = ["ZMDI;"]  # MDI INTERROGATE CCBS PARAMETER VALUES (MSS)

                cont=0
                for index, row in dataframe.iterrows():

                    # ZMDS: TYPE = , IND = , TIME = , CHA = , DTMF = ;
                    """
                        MDS:
                        TYPE = <Announcement Type>,
                        IND = <Announcement Index>,
                        TIME = <Announcement Duration>,
                        CHA = <Chargeability>,
                        [ DTMF = <DTMF Confirmation> ];
                    """
                    if str(dataframe[TYPE][index]) != "nan":
                        mml_command = "ZMDS:"
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND", valor=dataframe[IND][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TIME", valor=dataframe[TIME][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CHA", valor=dataframe[CHA][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DTMF", valor=dataframe[DTMF][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # ZMDM:T1 = , T4 = , T10 = : SUP = ;
                    """
                        MDM:
                        ( [ T1 = <Retention Timer>,
                        T4 = <Recall Timer>,
                        T10 = <Notification Timer> ]...:
                        [ SUP = <Mobile Access Method> ] )...;
                    """
                    if str(dataframe[T1][index]) != "nan":
                        mml_command = "ZMDM:"
                        mml_command = Core.formar_mml(mml_command, parametro="T1", valor=dataframe[T1][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="T4", valor=dataframe[T4][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="T10", valor=dataframe[T10][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUP", valor=dataframe[SUP][index], separador=",", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
