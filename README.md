# vSphere Virtual Machine Exporter

This repository contains a Python script that connects to a VMware vSphere
(vCenter) instance, gathers virtual machine inventory details and the last 30 days
of performance metrics (CPU, memory, and disk usage), and exports the results to
an Excel workbook.

## Requirements

- Python 3.9+
- [pyVmomi](https://github.com/vmware/pyvmomi)
- [pandas](https://pandas.pydata.org/)
- [openpyxl](https://openpyxl.readthedocs.io/)

Install the dependencies with:

```bash
pip install pyvmomi pandas openpyxl
```

## Usage

```bash
python vsphere_vm_export.py --vcenter <vcenter-host> --username <user>
```

You will be prompted for any missing credentials, including the password. By
default the script does **not** verify SSL certificates (many vCenter servers use
self-signed certificates). To enable SSL certificate verification, pass
`--verify-ssl`.

The script creates an Excel workbook named `vsphere_vm_report.xlsx` in the current
working directory unless another path is provided via `--output`.

Two worksheets are generated:

- **VM Summary** – Name, power state, guest OS, IP addresses, CPU, memory, storage
  capacity, and creation timestamp of each VM.
- **VM Metrics** – Time series data for CPU usage, memory usage, and disk usage
  percentages for the last 30 days.

Use `--interval` to control the sampling interval (in seconds) for performance
metrics. The default is 30 minutes (1800 seconds); adjust this as needed to match
your vCenter performance statistics retention settings.
