# Build stage
FROM mcr.microsoft.com/dotnet/sdk:8.0 AS build
WORKDIR /src

COPY . .
RUN dotnet restore
RUN dotnet publish -c Release -o /app/publish

# Runtime stage
FROM mcr.microsoft.com/dotnet/aspnet:8.0 AS final
WORKDIR /app

# Install Python and pip
RUN apt-get update \
    && apt-get install -y python3 python3-pip \
    && rm -rf /var/lib/apt/lists/*

# Install Python packages needed by your script
RUN pip3 install --no-cache-dir openpyxl

COPY --from=build /app/publish .

# Koyeb provides the port via PORT env var.
# ASP.NET Core should listen on it.
ENV ASPNETCORE_URLS=http://0.0.0.0:8000
ENV PORT=8000

EXPOSE 8000

ENTRYPOINT ["dotnet", "ThetisAutomation.dll"]