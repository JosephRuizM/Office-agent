from agents import ejecutar_agente_office


def main():
    print("🤖 Asistente de Office IA listo. Escribe 'salir' para terminar.\n")

    while True:
        peticion = input("¿Qué documento necesitas crear hoy?: ")
        if peticion.lower() in ["salir", "exit", "quit"]:
            break

        print("\n⏳ Procesando tu solicitud...\n")
        try:
            respuesta = ejecutar_agente_office(peticion)
            print(f"\n✅ Respuesta del Agente:\n{respuesta}\n")
        except Exception as e:
            print(f"\n❌ Ocurrió un error: {e}\n")


if __name__ == "__main__":
    main()
