<h1 align="center"><img align="center" src="Resources/app_icon.png" width="40" height="40"> NordWireConnect</h1>
<h2 align="center">Connect to NordVPN using Wireguard/OpenVPN!</h2>

## Disclaimer
> [!IMPORTANT]
> NordWireConnect is an app that is not made by NordVPN themselves and uses an unofficial method of connecting. Using this app will lack features that the main app may have. Please consider using the official app from [NordVPN](https://nordvpn.com/download/windows/) before trying this!

## What is NordWireConnect?
NordWireConnect is a Python application where you can connect to NordVPN using the official Wireguard/OpenVPN app without using the NordVPN app. This may be useful due to startup issues in the NordVPN app and you can't get the most suggested server in the original Wireguard/OpenVPN app.

## Access Token Setup
NordVPN Access Token is required in order to communicate to NordVPN servers. Find it by logging into your NordVPN account and create an access token for the duration you want. [NordVPN Dashboard](https://my.nordaccount.com/dashboard/nordvpn/)

## Installation
NordWireConnect and Wireguard/OpenVPN will require Administrator permissions before installing. After opening the EXE and allowing the UAC permission, it should start installing and launch automatically. After that, it will load in the bottom right of your task bar (right click to open the menu). After that, set up your Access Token in the Configuration menu and connect to a server!

## Features & Tweaks
- Custom DNS (default is set to NordVPN)
- Connection Channels (assign your computer to a channel in case to prevent conflicts on other computers on same account)
- Private LAN Splitting (Connect to private IP addresses while using VPN for the internet) 
- Pause VPN (Pause your VPN connection for a set amount of time)
- Allowed Subnets (Add subnets to allow access without VPN)
- Specialty Groups (Connect to a P2P, Double VPN, Onion over VPN server or Dedicated IP)
- Auto Reconnect (similar to Wireguard where if you restart while connected, you reconnect again after reboot)
- Load Swapping (If load is more than or equal to 50% (or set throttle), reconnect servers)
- Optimize Server List (Load only 500 servers on the Server dropdown menu instead of all 8000+ servers)
- Loss Connect Protection (Auto Reconnect if connection was lost by Wireguard)
- Server History (Store and see servers connected, limit 25 servers)
- Set Shortcuts (Creates Desktop Shortcuts)
- Brute End Wireguard (As a last resort, if Wireguard breaks, you can force end the process.)
- Plan Reminders (Reminds you before a certain amount of time that your NordVPN subscription is going to renew soon!)
- Debugging (Debug window is able to be opened in the app allowing log access)
- Beta Updates (Beta updates allow you to get testing updates)
- Data Usage Reminders (Reminds you once the monthly data usage has reached the limit given)
- Other Tweaks!

## Rebuilding
The following command (package dependencies), MSVC Build Tools and Python 3.12+ are needed to rebuild the NordWireConnect app: `pip install -r requirements.txt`. You will also need NSIS 3 to create the installer, so you will need to use the following command: `winget install NSIS.NSIS` or `choco install nsis -y`. After all packages are installed, run the `Rebuild.bat` file to compile and package an installer `.exe` in the `dist` folder (automatically created if not found). To skip attempts at signing, disable by setting the Signing environment variable: `set SKIP_SIGN=1`.

## Uninstall
If you want to uninstall the program, you may go to the Installed Apps menu in Windows Settings and uninstall the app. This will also require administrative permissions.