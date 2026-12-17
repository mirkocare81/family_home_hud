from app_2 import hash_password

nuove_password = {
    "famiglia": "Family2027",
    "Mirko": "Lorenzo!2011",
    "Elisa": "Lorenzo!2011",
    "Lorenzo": "Lorenzo!2011",
    "Giulia": "Lorenzo!2011",
}

print("=== HASH FAMIGLIA ('password') ===")
print(hash_password(nuove_password["famiglia"]))

print("\n=== HASH MEMBRI ('password_hash') ===")
for nome in ["Mirko", "Elisa", "Lorenzo", "Giulia"]:
    print(f"{nome}: {hash_password(nuove_password[nome])}")
