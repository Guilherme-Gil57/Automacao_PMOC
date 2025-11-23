🧊 Automatização de PMOC para Ar-Condicionado

Este projeto tem como objetivo automatizar a geração de documentos PMOC (Plano de Manutenção, Operação e Controle) para sistemas de ar-condicionado, seguindo o modelo utilizado pela Empresa Júnior de Engenharia da qual fiz parte.

A solução conecta um banco de dados mantido no Google Sheets — contendo informações técnicas extraídas dos manuais dos aparelhos — a um gerador automático de documentos em Python. Utilizando docx, pandas, numpy e tkinter, o programa constrói o arquivo final em Word e oferece uma interface simples para que qualquer membro da empresa possa utilizá-lo sem conhecimento prévio de programação.

Por fim, a aplicação foi empacotada como executável, permitindo que o usuário apenas insira algumas informações sensíveis, enquanto todo o processo de montagem do PMOC ocorre automaticamente. Isso reduziu drasticamente o tempo necessário para produzir documentos, especialmente quando diversos modelos de equipamentos estão envolvidos, além de padronizar a qualidade dos arquivos gerados.
