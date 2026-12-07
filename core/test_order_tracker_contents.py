from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse
from core.models import Company, OrderContainer, OrderContainerLine
from core.forms import OrderContainerLineForm, RetrieverOrderContainerLineForm
from core.demo_tracker import demo_item_aliases, SESSION_KEY


class OrderTrackerContentsTests(TestCase):
    def setUp(self):
        users = get_user_model()
        self.retriever = users.objects.create_user(username='RetrieverPackaging')
        self.demo = users.objects.create_user(username='LemonadeStandEx')
        self.other = users.objects.create_user(username='OtherCompany')
        self.company = Company.objects.create(owner=self.retriever, name='Retriever')
        Company.objects.create(owner=self.demo, name='Demo')
        other_company = Company.objects.create(owner=self.other, name='Other')
        self.order = OrderContainer.objects.create(company=self.company, customer_name='Internal', status='In Transit')
        self.line = OrderContainerLine.objects.create(container=self.order, item_description='Private product', pallets=3, units_per_pallet=100, mould_number='N2')
        self.other_order = OrderContainer.objects.create(company=other_company, customer_name='Other')
        OrderContainerLine.objects.create(container=self.other_order, item_description='Other product')

    def test_dashboard_and_editor_scope(self):
        self.client.force_login(self.retriever)
        self.assertContains(self.client.get(reverse('order_tracker')), 'Private product')
        self.assertContains(self.client.get(reverse('order_container_edit', args=[self.order.pk])), 'lines-0-mould_number')
        self.client.force_login(self.other)
        response = self.client.get(reverse('order_tracker'))
        self.assertContains(response, 'Other product')
        self.assertNotContains(response, 'Private product')
        self.assertNotContains(self.client.get(reverse('order_container_edit', args=[self.other_order.pk])), 'mould_number')

    def test_demo_dashboard_alias_and_session_edits(self):
        self.client.force_login(self.demo)
        response = self.client.get(reverse('order_tracker'))
        self.assertContains(response, demo_item_aliases(self.company)['Private product'])
        self.assertNotContains(response, 'Private product')
        self.assertNotContains(self.client.get(reverse('order_tracker_demo_detail', args=[self.order.pk])), 'mould_number')
        session = self.client.session
        session[SESSION_KEY] = {str(self.order.pk): {'lines': [{'item_description': 'Demo item', 'pallets': 7, 'units_per_pallet': 50}]}}
        session.save()
        self.assertContains(self.client.get(reverse('order_tracker')), '7 pallets')
        self.line.refresh_from_db()
        self.assertEqual(self.line.pallets, 3)

    def test_mould_form_permission_and_persistence(self):
        data = {'item_description': 'Private product', 'pallets': 3, 'units_per_pallet': 100, 'mould_number': 'N3'}
        form = OrderContainerLineForm(data, instance=self.line)
        self.assertTrue(form.is_valid())
        form.save()
        self.line.refresh_from_db()
        self.assertEqual(self.line.mould_number, 'N2')
        form = RetrieverOrderContainerLineForm(data, instance=self.line)
        self.assertTrue(form.is_valid())
        form.save()
        self.line.refresh_from_db()
        self.assertEqual(self.line.mould_number, 'N3')

    def test_inventory_search(self):
        OrderContainerLine.objects.create(container=self.order, item_description='Private product second line', mould_number='N2')
        delivered = OrderContainer.objects.create(company=self.company, customer_name='Delivered customer', status='Delivered')
        OrderContainerLine.objects.create(container=delivered, item_description='Private product', mould_number='N2')
        self.client.force_login(self.retriever)
        for query in ('PRIVATE PRODUCT', 'n2'):
            response = self.client.get(reverse('order_tracker'), {'q': query})
            self.assertEqual([c.pk for c in response.context['containers']], [self.order.pk])
            self.assertEqual([c.pk for c in response.context['delivered_containers']], [delivered.pk])
        self.client.force_login(self.other)
        OrderContainerLine.objects.filter(container=self.other_order).update(mould_number='N2')
        response = self.client.get(reverse('order_tracker'), {'q': 'n2'})
        self.assertFalse(response.context['containers'])
        response = self.client.get(reverse('order_tracker'), {'q': 'other product'})
        self.assertEqual([c.pk for c in response.context['containers']], [self.other_order.pk])

    def test_demo_inventory_search(self):
        self.client.force_login(self.demo)
        alias = demo_item_aliases(self.company)['Private product']
        for query in ('Private product', 'N2'):
            response = self.client.get(reverse('order_tracker'), {'q': query})
            self.assertFalse(response.context['containers'])
        response = self.client.get(reverse('order_tracker'), {'q': alias.lower()})
        self.assertEqual([c.pk for c in response.context['containers']], [self.order.pk])
        session = self.client.session
        session[SESSION_KEY] = {str(self.order.pk): {'lines': [{'item_description': 'Temporary item', 'pallets': 1, 'units_per_pallet': 10}]}}
        session.save()
        from core.demo_tracker import demo_item_alias
        edited_alias = demo_item_alias('Temporary item', demo_item_aliases(self.company))
        response = self.client.get(reverse('order_tracker'), {'q': edited_alias})
        self.assertEqual([c.pk for c in response.context['containers']], [self.order.pk])
