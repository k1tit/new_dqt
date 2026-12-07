"""Экспорт рабочего прогонщика FastDataQualityChecker из core/checker.py."""

from .checker import FastDataQualityChecker
from .memory_manager import MemoryManager
__all__ = ['FastDataQualityChecker', 'MemoryManager']