# Usa uma imagem base oficial para Shiny que já vem com muitas ferramentas
FROM rocker/shiny-verse:latest

# Instala dependências do sistema operacional que o pacote 'pdftools' precisa
# O comando "RUN" executa comandos no terminal do servidor que será criado
RUN apt-get update && apt-get install -y \
    libpoppler-cpp-dev \
    && rm -rf /var/lib/apt/lists/*

# Copia o arquivo da nossa aplicação para a pasta correta dentro do "pacote"
COPY app.R /srv/shiny-server/

# Instala os pacotes R que são específicos da nossa aplicação
# (mesmo que alguns já venham na imagem base, é bom garantir)
RUN R -e "install.packages(c('shiny', 'pdftools', 'stringr', 'dplyr', 'tidyr', 'openxlsx', 'bslib'), repos='http://cran.rstudio.com/')"

# A imagem base já sabe que precisa expor a porta 3838 e iniciar o Shiny Server.
# Por isso, não precisamos de mais nada.