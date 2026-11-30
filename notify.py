"""
Notificacion nativa de macOS, compartida por run_all.py y auto_update.py.

El texto se pasa a osascript como *argumentos* (argv), no incrustado en el codigo
AppleScript: asi no hay que escapar comillas/acentos (la primera version armaba el
script con repr() de Python, que usa comillas simples - AppleScript solo entiende
dobles - y la notificacion nunca aparecia, sin ningun error visible).

Best-effort: nunca levanta excepcion (una notificacion rota no debe ser la razon por la
que falla el pipeline). Devuelve True si osascript salio con codigo 0.
"""
import subprocess


def notify(title, message, sound='Basso'):
    print(f'[notificacion] {title}: {message}', flush=True)
    script = [
        'on run argv',
        'display notification (item 1 of argv) with title (item 2 of argv) sound name (item 3 of argv)',
        'end run',
    ]
    cmd = ['osascript']
    for line in script:
        cmd += ['-e', line]
    cmd += [message, title, sound]
    try:
        result = subprocess.run(cmd, timeout=15, capture_output=True, text=True)
        if result.returncode != 0:
            print(f'(osascript fallo: {result.stderr.strip()})', flush=True)
        return result.returncode == 0
    except Exception as e:
        print(f'(no se pudo mostrar la notificacion nativa: {e})', flush=True)
        return False


if __name__ == '__main__':
    import sys
    ok = notify(sys.argv[1] if len(sys.argv) > 1 else 'Pipeline SBS',
                sys.argv[2] if len(sys.argv) > 2 else 'Prueba de notificacion')
    sys.exit(0 if ok else 1)
