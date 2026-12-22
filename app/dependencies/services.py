"""FastAPI dependency factories for application services (A6).

Override in tests via ``app.dependency_overrides``::

    from app.dependencies.services import get_archive_service

    app.dependency_overrides[get_archive_service] = lambda: fake_service

See ``tests/test_archive_endpoints.py`` for a working example.
"""
from __future__ import annotations

from fastapi import Depends

from app.dependencies.auth import get_auth_repository
from app.repositories.auth_repository import AuthRepository
from app.services.admin_service import AdminService
from app.services.auth_service import AuthService
from app.core.settings import get_settings
from app.services.archive_service import ArchiveService
from app.services.balcony_card_service import BalconyCardService
from app.services.supply_contract_service import SupplyContractService
from app.services.commercial_calculation_service import CommercialCalculationService
from app.services.commercial_service import CommercialService
from app.services.commercial_wizard_step_service import CommercialWizardStepService
from app.services.commercial_workflow_service import CommercialWorkflowService
from app.services.delivery_schedule_service import DeliveryScheduleService
from app.services.draft_store import DraftStore
from app.services.gsm_export_service import GsmExportService
from app.services.gsm_report_service import GsmReportService
from app.services.gsm_generation_service import GsmGenerationService
from app.services.gsm_overview_service import GsmOverviewService
from app.services.gsm_registry_service import GsmRegistryService
from app.services.gsm_reset_service import GsmResetService
from app.services.gsm_transaction_service import GsmTransactionService
from app.services.nomenclature_import_service import NomenclatureImportService
from app.services.guid_explain_service import GuidExplainService
from app.services.guid_replace_service import GuidReplaceService
from app.services.nomenclature_queue_service import NomenclatureQueueService
from app.services.offers_service import OffersService
from app.services.pile_cost_service import PileCostService
from app.services.price_desk_service import PriceDeskService
from app.services.production_capacity_service import ProductionCapacityService
from app.services.production_planning_service import ProductionPlanningService
from app.services.production_service import ProductionService
from app.services.sgp_service import SgpService
from app.services.carrier_service import CarrierService
from app.services.shipment_service import ShipmentService


def get_production_planning_service() -> ProductionPlanningService:
    return ProductionPlanningService()


def get_production_service() -> ProductionService:
    planning_service = get_production_planning_service()
    return ProductionService(
        plan_repository=planning_service.plan_repository,
        planning_service=planning_service,
    )


def get_sgp_service() -> SgpService:
    from app.repositories.kp_repository import KpRepository

    return SgpService(db_path=KpRepository().db_path)


def get_production_capacity_service() -> ProductionCapacityService:
    from app.repositories.kp_repository import KpRepository

    return ProductionCapacityService(db_path=KpRepository().db_path)


def get_shipment_service() -> ShipmentService:
    from app.repositories.kp_repository import KpRepository
    from app.repositories.shipment_repository import ShipmentRepository

    db_path = KpRepository().db_path
    repo = ShipmentRepository(db_path=db_path)
    return ShipmentService(db_path=db_path, repo=repo)


def get_carrier_service() -> CarrierService:
    from app.repositories.kp_repository import KpRepository

    return CarrierService(db_path=KpRepository().db_path)


def get_counterparties_service() -> CounterpartiesService:
    from app.repositories.kp_repository import KpRepository
    from app.services.counterparties_service import CounterpartiesService

    return CounterpartiesService(db_path=KpRepository().db_path)


def get_balcony_card_service() -> BalconyCardService:
    from app.repositories.kp_repository import KpRepository

    return BalconyCardService(db_path=KpRepository().db_path)


def get_commercial_service() -> CommercialService:
    return CommercialService()


def get_offers_service() -> OffersService:
    return OffersService()


def get_commercial_workflow_service() -> CommercialWorkflowService:
    return CommercialWorkflowService()


def get_commercial_wizard_step_service() -> CommercialWizardStepService:
    return CommercialWizardStepService(
        calculation_service=CommercialCalculationService(),
        draft_store=DraftStore(),
    )


def get_admin_service() -> AdminService:
    return AdminService()


def get_archive_service() -> ArchiveService:
    return ArchiveService()


def get_supply_contract_service() -> SupplyContractService:
    return SupplyContractService(db_path=str(get_settings().plita_db_path))


def get_nomenclature_import_service() -> NomenclatureImportService:
    return NomenclatureImportService()


def get_nomenclature_queue_service() -> NomenclatureQueueService:
    return NomenclatureQueueService()


def get_guid_explain_service() -> GuidExplainService:
    return GuidExplainService()


def get_guid_replace_service() -> GuidReplaceService:
    settings = get_settings()
    return GuidReplaceService(str(settings.plita_db_path), str(settings.pb_db_path))


def get_price_desk_service() -> PriceDeskService:
    return PriceDeskService()


def get_pile_cost_service() -> PileCostService:
    return PileCostService()


def get_delivery_schedule_service() -> DeliveryScheduleService:
    from app.repositories.kp_repository import KpRepository

    return DeliveryScheduleService(db_path=KpRepository().db_path)


def get_gsm_timesheet_service():
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository
    from app.services.gsm_timesheet_service import GsmTimesheetService

    return GsmTimesheetService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_transaction_service() -> GsmTransactionService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    return GsmTransactionService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_registry_service() -> GsmRegistryService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    return GsmRegistryService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_generation_service() -> GsmGenerationService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    return GsmGenerationService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_overview_service() -> GsmOverviewService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    return GsmOverviewService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_export_service() -> GsmExportService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    return GsmExportService(repo=GsmRepository(db_path=KpRepository().db_path))


def get_gsm_report_service() -> GsmReportService:
    from app.repositories.gsm_repository import GsmRepository
    from app.repositories.kp_repository import KpRepository

    repo = GsmRepository(db_path=KpRepository().db_path)
    return GsmReportService(
        repo=repo,
        export_service=GsmExportService(repo=repo),
    )


def get_gsm_reset_service() -> GsmResetService:
    from app.repositories.kp_repository import KpRepository

    return GsmResetService(db_path=KpRepository().db_path)


def get_auth_service(
    repository: AuthRepository = Depends(get_auth_repository),
) -> AuthService:
    return AuthService(repository=repository)
