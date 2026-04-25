import platform
import psutil
import subprocess
import json
import os
import argparse

def get_os_info():
    os_info = {
        "System": platform.system(),
        "Node Name": platform.node(),
        "Release": platform.release(),
        "Version": platform.version(),
        "Machine": platform.machine(),
        "Processor": platform.processor()
    }
    return os_info

def get_disk_info():
    disks = {}
    partitions = psutil.disk_partitions()
    for partition in partitions:
        try:
            usage = psutil.disk_usage(partition.mountpoint)
            disks[partition.device] = {
                "Mountpoint": partition.mountpoint,
                "File System": partition.fstype,
                "Total (GB)": round(usage.total / (1024 ** 3), 2),
                "Used (GB)": round(usage.used / (1024 ** 3), 2),
                "Free (GB)": round(usage.free / (1024 ** 3), 2),
                "Usage (%)": usage.percent
            }
        except PermissionError:
            continue
    return disks

def get_installed_software():
    software_list = []

    try:
        output = subprocess.check_output(
            'wmic product get name,version', shell=True, stderr=subprocess.DEVNULL
        )
        decoded_output = output.decode(errors="ignore").split("\n")
        for line in decoded_output[1:]:
            parts = line.strip().split()
            if len(parts) >= 2:
                name = " ".join(parts[:-1])
                version = parts[-1]
                software_list.append({"Name": name, "Version": version})
    except Exception:
        if platform.system() == "Linux":
            try:
                output = subprocess.check_output(
                    ['dpkg', '--get-selections'], stderr=subprocess.DEVNULL
                ).decode()
                for line in output.splitlines():
                    if '\t' in line:
                        name, status = line.split('\t', 1)
                        software_list.append({"Name": name, "Status": status})
            except Exception:
                software_list.append({"Error": "Cannot fetch software list on Linux"})
        else:
            software_list.append({"Info": "Software listing not supported on this OS"})

    return software_list

def get_memory_info():
    mem = psutil.virtual_memory()
    return {
        "Total (GB)": round(mem.total / (1024 ** 3), 2),
        "Available (GB)": round(mem.available / (1024 ** 3), 2),
        "Used (GB)": round(mem.used / (1024 ** 3), 2),
        "Usage (%)": mem.percent
    }

def get_cpu_info():
    return {
        "Physical Cores": psutil.cpu_count(logical=False),
        "Total Cores": psutil.cpu_count(logical=True),
        "Max Frequency (MHz)": psutil.cpu_freq().max if psutil.cpu_freq() else None,
        "Current Frequency (MHz)": psutil.cpu_freq().current if psutil.cpu_freq() else None,
        "CPU Usage (%)": psutil.cpu_percent(interval=1)
    }

def get_network_info():
    net_info = {}
    addrs = psutil.net_if_addrs()
    stats = psutil.net_if_stats()
    for iface, addr_list in addrs.items():
        net_info[iface] = {
            "Addresses": [addr.address for addr in addr_list if addr.family.name in ["AF_INET", "AF_INET6"]],
            "Is Up": stats[iface].isup if iface in stats else None,
            "Speed (Mbps)": stats[iface].speed if iface in stats else None
        }
    return net_info

def main():
    parser = argparse.ArgumentParser(description="Collect system details and save to JSON.")
    parser.add_argument("-o", "--output", type=str, default="system_details.json", help="Output JSON file path")
    args = parser.parse_args()

    system_details = {
        "OS Information": get_os_info(),
        "Disk Information": get_disk_info(),
        "Memory Information": get_memory_info(),
        "CPU Information": get_cpu_info(),
        "Network Information": get_network_info(),
        "Installed Software": get_installed_software()
    }

    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(system_details, f, indent=4)

    print(f"✅ System details saved to '{args.output}'")

if __name__ == "__main__":
    main()