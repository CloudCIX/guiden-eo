# The Euro-Office version CloudCIX runs. The digest (multi-arch) is what is built; the tag is there for
# people and for Dependabot, which opens a pull request when Euro-Office publishes a newer version. To move by hand,
# look the new version's digest up with:
#   docker buildx imagetools inspect ghcr.io/euro-office/documentserver:<tag>
FROM ghcr.io/euro-office/documentserver:v9.3.10@sha256:cf72abbbd8a1b2ab0516eb5f5a486c826debe763e1b73cf287d332443d03e486

# Ubuntu's security updates published since Euro-Office built its image (its nginx, for one, had four fixable HIGH
# vulnerabilities in v9.3.8). Keeps each changed package's own config files, so Euro-Office's nginx settings stay.
RUN apt-get update \
 && DEBIAN_FRONTEND=noninteractive apt-get -y -o Dpkg::Options::=--force-confold upgrade \
 && apt-get clean && rm -rf /var/lib/apt/lists/*

LABEL org.opencontainers.image.source="https://github.com/CloudCIX/guiden-eo" \
      org.opencontainers.image.description="Euro-Office Document Server with the CloudCIX Guiden plugin"

COPY runtime/v1/ \
    /var/www/euro-office/documentserver/sdkjs-plugins/v1/

COPY plugin/cloudcix-guiden/ \
    /var/www/euro-office/documentserver/sdkjs-plugins/cloudcix-guiden/

# The editor's web server sends a file's .gz copy when there is one, so remove any the base image had for the files
# above; otherwise browsers would keep getting the image's old copies.
RUN find /var/www/euro-office/documentserver/sdkjs-plugins/v1 \
         /var/www/euro-office/documentserver/sdkjs-plugins/cloudcix-guiden \
         -name '*.gz' -delete
