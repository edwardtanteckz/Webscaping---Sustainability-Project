from datetime import datetime
import logging
import sys
 
today = datetime.today().strftime('%Y%m%d')
FMT = "%(asctime)s - %(levelname)s - %(message)s"


def _make_logger(name: str, log_file: str) -> logging.Logger:
    """Create a named logger with its own file + stream handlers."""
    logger = logging.getLogger(name)
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    logger.propagate = False
 
    formatter = logging.Formatter(FMT)
 
    fh = logging.FileHandler(log_file, encoding='utf-8')
    fh.setFormatter(formatter)
    logger.addHandler(fh)
 
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(formatter)
    logger.addHandler(sh)
 
    return logger
 
 
class logger:
    def __init__(self, name="app"):
        self.logger = _make_logger(name, f"logs/{name}_{today}.log")
 
    def info(self, message):
        self.logger.info(message)
 
    def error(self, message):
        self.logger.error(message)
 
    def warning(self, message):
        self.logger.warning(message)