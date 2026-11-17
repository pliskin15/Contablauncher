"""
compartilhado — código de negócio usado por mais de um módulo do Prisma.

    base/         utilitários (cancelamento, helpers, validação, exportação, workers)
    conciliacao/  conciliações Cartões (Getnet), PIX QR Code e PIX Maquineta — regras e telas

Veio do módulo Caixa (versão mais atual das regras); o Caixa mantém apelidos em core/ e ui/.
Só importa `core.auth` (que os dois módulos têm) e o estilo comum (plataforma.ui.estilo).
"""
