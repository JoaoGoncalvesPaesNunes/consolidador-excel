import sys,logging
from pathlib import Path
from PySide6.QtWidgets import QApplication
from interface.janela_principal import Window
if __name__=='__main__':
    folder=Path.home()/'.consolidador_excel'; folder.mkdir(exist_ok=True)
    logging.basicConfig(filename=folder/'app.log',level=logging.INFO,format='%(asctime)s %(levelname)s %(message)s')
    app=QApplication(sys.argv); w=Window(); w.show(); sys.exit(app.exec())
