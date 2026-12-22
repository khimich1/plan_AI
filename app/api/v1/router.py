from __future__ import annotations

from fastapi import APIRouter

from app.api.v1.endpoints import (
    admin,
    archive,
    auth,
    balcony_card,
    commercial,
    counterparties,
    delivery_schedule,
    gsm,
    health,
    logistics,
    managers,
    nomenclature,
    notifications,
    offers,
    price_desk,
    production,
)

router = APIRouter()
router.include_router(health.router)
router.include_router(auth.router)
router.include_router(managers.router)
router.include_router(commercial.router)
router.include_router(balcony_card.router)
router.include_router(counterparties.router)
router.include_router(offers.router)
router.include_router(archive.router)
router.include_router(delivery_schedule.router)
router.include_router(production.router)
router.include_router(logistics.router)
router.include_router(gsm.router)
router.include_router(admin.router)
router.include_router(nomenclature.router)
router.include_router(price_desk.router)
router.include_router(notifications.router)

