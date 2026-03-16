import hashlib

print("=== Password Hash Generator ===\n")

# Generate hash for admin
admin_password = input("Enter password for 'admin': ")
admin_hash = hashlib.sha256(admin_password.encode()).hexdigest()

# Generate hash for lakshmi
lakshmi_password = input("Enter password for 'lakshmi': ")
lakshmi_hash = hashlib.sha256(lakshmi_password.encode()).hexdigest()

print("\n=== Copy these into your secrets.toml ===\n")
print('[credentials]')
print(f'admin = "{admin_hash}"')
print(f'lakshmi = "{lakshmi_hash}"')