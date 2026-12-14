## Primeira versão
- **Menus:** um menu único com 15 opções, tudo misturado.
- **Salvar dados:** os dados ficavam só na memória e sumiam quando o programa fechava.
- **IDs:** o ID era `len(lista) + 1`, que repetia números depois de apagar algo.
- **Busca por ID:** cada função repetia o mesmo `for` para achar o item.
- **Pets:** cadastrar, listar, procurar, apagar e anotar observação. Editar mudava só o nome.
- **Produtos:** cadastrar, listar e apagar. Editar mudava só a quantidade.
- **Serviços:** só cadastrar e listar.
- **Agendamentos:** só agendar e listar, sem ID. O programa só conferia se o horário estava ocupado.
- **Erros:** digitar uma letra no lugar de um número, ou uma data errada, fechava o programa.
- **Tela:** não era limpa, e o texto ia se acumulando.

## Versão nova
- **Menus:** um menu principal com 4 áreas (Pets, Produtos, Serviços, Agendamentos), cada uma com seu submenu. A tela é limpa e o programa espera um ENTER antes de limpar.
- **Salvar dados:** os dados são salvos em `dados_petshop.xlsx` e carregados quando o programa abre.
- **IDs:** a função `proximo_id()` cria IDs que não se repetem.
- **Busca por ID:** a função `escolher()` faz a busca em um lugar só.
- **Pets:** editar agora muda nome, espécie e tutor.
- **Produtos:** editar agora muda nome, preço e quantidade.
- **Serviços:** ganharam editar e apagar.
- **Agendamentos:** ganharam ID, editar e cancelar. A função `horario_livre()` valida a data e a hora e confere se o fim vem depois do início.
- **Erros:** o programa mostra "Valor inválido" e volta ao menu, sem fechar.
