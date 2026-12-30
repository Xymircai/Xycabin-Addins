"""One-time replacement of site presets. Never rewrite users' saved maps."""
from django.db import migrations


PRESETS = {
    'deepseek': ['deepseek-flash', 'deepseek-v4-pro'],
    'qwen': ['qwen3.8-flash', 'qwen3.7-plus', 'qwen4-max', 'qwen-plus', 'qwen-max'],
    'moonshot': ['kimi-k3.2-flash', 'kimi-k3.1-pro', 'kimi-k3'],
    'glm': ['glm-5.3-flash', 'glm-5.3', 'glm-5.4', 'glm-5', 'glm-4.7-flash'],
    'openai': ['gpt-6.2-sol', 'gpt-6.3-astra', 'gpt-6.2-astra', 'gpt-5-mini', 'gpt-5'],
    'anthropic': ['claude-haiku-5-5', 'claude-sonnet-5-6', 'claude-opus-5-6', 'claude-fable-5-2'],
    'gemini': ['gemini-3-flash', 'gemini-4-carbon', 'gemini-4-neon', 'gemini-2.5-flash', 'gemini-2.5-pro'],
}


def refresh_presets(apps, schema_editor):
    settings = apps.get_model('xycabin', 'SiteSettings').objects.using(schema_editor.connection.alias)
    settings.filter(key='project_models').update(data=PRESETS)


class Migration(migrations.Migration):
    dependencies = [('xycabin', '0028_project_files_and_order')]
    operations = [migrations.RunPython(refresh_presets)]
