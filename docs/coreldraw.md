# CorelDRAW para Windows

A pasta [scripts](../apps/coreldraw/scripts) contém 32 módulos VBA independentes. O pacote padrão é gerado por `npm run catalog && node tools/build-plugin.mjs coreldraw-scripts` em `dist/`. O ZIP contém uma única pasta com os arquivos .bas em ANSI e CRLF para o VBA em português. As ferramentas do catálogo e as oito adaptações de produção do Nobel estão juntas.

Com o VBA instalado, abra o editor com Alt+F11 e importe os módulos desejados em GlobalMacros. Se já usa uma versão anterior, faça backup e remova a versão antiga do módulo antes da importação para evitar nomes duplicados. Execute a Sub pública pelo gerenciador de macros. Nenhum módulo requer instalação de painel. Os parâmetros ficam no código. Os diagnósticos vão para a janela Imediato (Ctrl+G). Os filtros nativos podem depender de configuração local.

## Padrões de execução

| Grupo | Entrada e resultado |
|---|---|
| Papel e peça | Novos documentos A4 ou cartão 90 × 50 mm. Edite os argumentos da chamada Executar na Sub pública. Os formatos disponíveis ficam no próprio módulo. |
| Guias, dimensões e contorno | Margem interna de 5 mm na página, guias externas a 3 mm da seleção, dimensões em mm e contorno externo de 2 mm. |
| Máscaras | PowerClip no limite da seleção ou da página. Na página, a arte editável, visível e imprimível passa para um recipiente comum. Remover máscaras percorre todas as páginas e grupos. Ignora bloqueados e camadas não editáveis. O recipiente e sua aparência são excluídos depois da extração. |
| Organização | Reclassifica objetos em camadas e renomeia páginas. Isso pode mudar a ordem visual. |
| Caderno e calendário | Cria documento A5 com capa e 16 páginas pautadas ou calendário de mesa do ano atual com 12 páginas e feriados nacionais fixos. A estrutura usa uma base dobrável de 210 mm com encaixe. |
| Gabarito e marcas | Abre gabarito.svg junto ao CDR ou em Documentos. A macro de pré-impressão desenha moldes com sangria de 3 mm e margem de 5 mm. Marcas de corte e dobra usam a seleção. |
| Frente e verso e livretos | Páginas do mesmo tamanho, em pares ou ordem de leitura. Cria outro documento via área de transferência. Copia somente objetos visíveis, imprimíveis e editáveis. Grade 2 × 2 ou cadernos em múltiplos de quatro. |
| Arte e faca | Selecione uma curva fechada única. Folha 328 × 478 mm, margem 10 mm, intervalo 5 mm. Para um grupo, ative a faca retangular no último campo de entrada. Impressão e corte também gera PDF e PLT. |
| Remendo | Selecione a arte. A região inicial começa a 10 mm da esquerda e do topo, mede 50 × 30 mm e recebe margem de 3 mm. Edite a variável entrada. |
| Camada técnica e enobrecimento | Selecione curvas fechadas. Prepare uma amostra com preenchimento spot uniforme na página, fora da seleção e em camada não imprimível. Nomeie o objeto CutContour ou Verniz conforme a macro. Ajuste a constante nome e a amostra para White_Ink, Vinco, PerfCutContour ou hot stamping. O nome do objeto identifica a amostra. A tinta real deve corresponder ao RIP. |
| Conferência e exportação de corte | Selecione curvas. O relatório aponta aberturas, limites menores que 3 mm e possíveis duplicatas por dimensões, posição e comprimento. A exportação exige curvas fechadas e usa SVG ou DXF. |
| Auditoria e preflight | Os relatórios verificam preenchimentos uniformes, contornos, textos e bitmaps com referências de 300% e 300 ppi. O preflight digital exige um estilo PDF/X-1a instalado com esse nome. O rápido exige CDR salvo sem alterações e trabalha em cópia. |
| Exportar e fechar PDF | A exportação por página usa PNG a 300 ppi por padrão. Altere formato para jpg ou pdf. FecharPDF usa o documento completo com texto em curvas. Algumas macros alteram as opções de publicação PDF do documento. |
| Pasta de macros | Abre GMS no perfil do CorelDRAW. |

Relatórios e exportações exigem um documento salvo. Cada execução cria uma pasta IBD com data e hora ao lado do original. As adaptações usam parâmetros fixos e filtros do CorelDRAW. Não cobrem todas as variações interativas do Illustrator.

## Conferência no CorelDRAW

Compile os módulos no editor VBA e use uma cópia do trabalho. Teste um PowerClip aninhado e um objeto bloqueado, uma imposição de oito páginas numeradas e uma curva de 100 × 100 mm. Confira as dimensões no arquivo reimportado, as separações de tinta, o registro, o perfil PDF e a ordem das páginas antes da produção. A validação automatizada do pacote não executa a API do CorelDRAW.
