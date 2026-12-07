from django.db import migrations, models


class Migration(migrations.Migration):
    dependencies = [("core", "0032_ordercontainer_origin_country_and_owner_length")]
    operations = [
        migrations.AddField(model_name="ordercontainerline", name="mould_number",
                            field=models.CharField(max_length=50, blank=True, default="")),
    ]
