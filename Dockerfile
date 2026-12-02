FROM --platform=$BUILDPLATFORM mcr.microsoft.com/dotnet/sdk:10.0 AS build
ARG TARGETARCH=amd64
WORKDIR /src
COPY Directory.Build.props ./
COPY src/ ./src/
RUN dotnet publish src/M365Orchestrator.Web/M365Orchestrator.Web.csproj -c Release -a $TARGETARCH -p:UseAppHost=false -o /out/web \
 && dotnet publish src/M365Orchestrator.Worker/M365Orchestrator.Worker.csproj -c Release -a $TARGETARCH -p:UseAppHost=false -o /out/worker

FROM mcr.microsoft.com/dotnet/aspnet:10.0 AS runtime
RUN install -d -o app -g app -m 0700 /data/keys \
 && install -d -o app -g app -m 0700 /data/certs \
 && install -d -o app -g app -m 0750 /data/sppkg_store
WORKDIR /app
USER app

FROM runtime AS web
COPY --from=build /out/web .
ENTRYPOINT ["dotnet", "M365Orchestrator.Web.dll"]

FROM runtime AS worker
COPY --from=build /out/worker .
ENTRYPOINT ["dotnet", "M365Orchestrator.Worker.dll"]

FROM postgres:16-alpine AS backup
RUN apk add --no-cache restic
COPY deploy/backup.sh /usr/local/bin/backup
ENTRYPOINT ["/bin/sh", "/usr/local/bin/backup"]
