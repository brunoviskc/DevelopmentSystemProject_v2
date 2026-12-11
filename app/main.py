from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse

from app.api.routes import router
from app.config import APP_DESCRIPTION, APP_TITLE, APP_VERSION, CORS_ORIGINS
from app.infrastructure.mdb_reader import MdbInvalidFormatError, MdbReadError


def create_app() -> FastAPI:
    application = FastAPI(
        title=APP_TITLE,
        description=APP_DESCRIPTION,
        version=APP_VERSION,
    )

    application.add_middleware(
        CORSMiddleware,
        allow_origins=CORS_ORIGINS,
        allow_credentials=CORS_ORIGINS != ["*"],
        allow_methods=["*"],
        allow_headers=["*"],
    )

    @application.exception_handler(MdbInvalidFormatError)
    async def handle_invalid_mdb(_request: Request, exc: MdbInvalidFormatError) -> JSONResponse:
        return JSONResponse(status_code=400, content={"detail": str(exc)})

    @application.exception_handler(MdbReadError)
    async def handle_mdb_read_error(_request: Request, exc: MdbReadError) -> JSONResponse:
        return JSONResponse(status_code=422, content={"detail": str(exc)})

    application.include_router(router)
    return application


app = create_app()
