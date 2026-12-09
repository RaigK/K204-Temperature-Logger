# K204 Temperature Logger (Voltcraft)

Command-line data logger for the **Voltcraft K204** 4-channel thermocouple thermometer.
It reads the four temperature channels over the serial/USB interface and writes them directly to an **Excel (.xlsx)** file, with an optional live plot.

## Features

- Interactive setup: choose COM port, file prefix, number of cycles (0 = endless) and interval
- Custom names for channels T1–T4
- Excel output with timestamp and elapsed time
- Live plot of all channels (if matplotlib is installed)
- Settings are stored in `k204_config.json`
- Stop at any time with `Ctrl+C`

## Getting started

### Windows executable

Download `K204_Excel_Logger.exe` from the [latest release](https://github.com/RaigK/K204-Temperature-Logger/releases) and run it – no Python installation needed.

### From source

```bash
pip install -r requirements.txt
python K204_Excel_Logger.py
```

## Build the executable

```bash
pip install pyinstaller
pyinstaller K204_Excel_Logger.spec
```

## Related

- [K204-UI](https://github.com/RaigK/K204-UI) – graphical version with live plot and settings dialog
