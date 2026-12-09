"""Redefine a senha de um usuário do painel (rodar no próprio PC). A senha é digitada aqui e salva só como hash."""
import getpass
import os
import sqlite3

from werkzeug.security import generate_password_hash

con = sqlite3.connect(os.path.join(os.path.dirname(os.path.abspath(__file__)), "envios.db"))
usuarios = [r[0] for r in con.execute("SELECT usuario FROM usuarios ORDER BY admin DESC, usuario")]
print("Usuários:", ", ".join(usuarios))
usuario = (input(f"Usuário [{usuarios[0]}]: ").strip().lower() or usuarios[0])
if usuario not in usuarios:
    raise SystemExit("Usuário não encontrado.")
while True:
    s1 = getpass.getpass("Nova senha (mín. 8 caracteres, não aparece ao digitar): ")
    s2 = getpass.getpass("Repita a senha: ")
    if len(s1) >= 8 and s1 == s2:
        break
    print("As senhas não batem ou têm menos de 8 caracteres. Tente de novo.\n")
with con:
    con.execute("UPDATE usuarios SET senha_hash=?, ativo=1 WHERE usuario=?", (generate_password_hash(s1), usuario))
print(f"\nSenha de '{usuario}' alterada. Já pode entrar no site.")
