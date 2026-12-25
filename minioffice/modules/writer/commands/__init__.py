"""Command layer of MiniWriter: ribbon button -> Command -> editor controller (WriterTab) -> document model."""
from minioffice.modules.writer.commands.command_manager import Command, CommandManager, Status

__all__ = ["Command", "CommandManager", "Status"]
