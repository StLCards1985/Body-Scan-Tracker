# Body Scan Tracker settings.
# Copy this file to config.sh in the same folder, edit the values, then run
# "Install on Mac.command". config.sh is ignored by Git so local network details
# stay out of the repository.

# SMB share to mount, as entered in Finder > Go > Connect to Server.
SHARE_URL="smb://nas.example.com/Users"

# Scans folder, relative to the mounted share.
SCANS_SUBPATH="your-user/Documents/RLT Body Scans"
