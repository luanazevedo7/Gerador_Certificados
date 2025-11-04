# Aqui é a criação do menu inicial do programa

import os
from gerador_curso1 import motor_gerador_curso1
from gerador_curso2 import motor_gerador_curso2

# Aqui é o menu inicial, adicionar mais opções se tiver mais cursos
def menu_principal():
    """Exibe o menu e direciona o usuário para o gerador escolhido."""

    while True:
        os.system('cls' if os.name == 'nt' else 'clear')  # Limpa o console
        print("=============================================")
        print("🏆 GESTOR DE GERAÇÃO DE CERTIFICADOS 🏆")
        print("=============================================")
        print("Selecione o tipo de certificado que deseja gerar:")
        print("1 - Certificados do curso1")
        print("2 - Certificados do curso2")
        print("0 - Sair")
        print("---------------------------------------------")

        escolha = input("Digite o número da opção desejada: ")

        if escolha == '1':
            motor_gerador_curso1()
        elif escolha == '2':
            motor_gerador_curso2()
        # Adicione mais elif para os outros cursos que tiver.
        elif escolha == '0':
            print("\nObrigado por usar o Gerador de Certificados. Até mais!")
            break
        else:
            print("\nOpção inválida. Tente novamente.")
            input("Pressione Enter para continuar.")


if __name__ == '__main__':
    menu_principal()